# officecli-agent

English | [日本語](README-ja.md)

An open-source AI agent **VSTO add-in** for Word / Excel / PowerPoint (Windows desktop).

![The task pane in Word summarising the open document and changing its title](docs/images/word-en.png)

*In Word: the agent lists the key points of the open document in the chat and changes the document title.*

- **Agent**: [GitHub Copilot SDK](https://github.com/microsoft/copilot-sdk) (the agent runtime of Copilot CLI). Works with either a Copilot subscription (CLI sign-in) or **BYOK** (your own keys for OpenAI / Azure OpenAI / Anthropic / Ollama, etc.). There is no custom OAuth implementation.
- **Document editing**: [OfficeCLI](https://github.com/iOfficeAI/OfficeCLI) is wired in as a host-side tool (the host runs the CLI directly). It enables high-fidelity OOXML-level editing: pivots, tracked changes, animations, equations, Mermaid diagrams, template merges, issue diagnostics, screenshots and more.
- **Live editing**: Reads and writes the *currently open* document directly through the Office COM object model (undoable).
- **Importing other files**: The agent reads `.docx` / `.xlsx` / `.pptx` files on your PC and inserts them into the open document (Word: insert into the body/selection, PowerPoint: insert slides, Excel: add sheets).
- **Generating pictures**: with an image generation provider set in the task pane (OpenAI `gpt-image-2.6-flare`, Google Gemini "Nano Banana 2", Azure OpenAI, or any server with the OpenAI Images API), "generate a picture of … and insert it here" makes the agent create the image (`office_generate_image`) and place it in the open document. See [Image generation](#image-generation).
- **Inserting pictures**: `office_insert_image` puts PNG / JPEG / GIF / BMP / TIFF / SVG / EMF / WMF files into the open document (Word: at the selection, Excel: at a cell, PowerPoint: on a slide).

The task pane and ribbon follow the Office UI language: Japanese in Japanese environments, English everywhere else.

## Install

1. Download `OfficeCliAgent-Setup-<version>.exe` from the [latest release](https://github.com/straygizmo/OfficeCLI-Agent/releases/latest) and run it. It installs per user (no administrator rights) into `%LOCALAPPDATA%\Programs\OfficeCliAgent` and registers the Word / Excel / PowerPoint add-ins. Close Office first.
2. The installer is not code-signed, so Windows SmartScreen shows "Windows protected your PC". Click **More info** → **Run anyway**. The add-ins are trusted for your user account by the installer, so Office does not ask again.
3. Install the things the installer does not bundle (see [Requirements](#requirements-windows)): Node.js, OfficeCLI, and either a Copilot sign-in or a BYOK key.
4. Open Word, Excel or PowerPoint and click **Agent** in the **OfficeCLI** group at the right end of the Home tab.

Uninstall from Settings → Apps. Your settings and logs in `%LOCALAPPDATA%\OfficeCliAgent` and `%USERPROFILE%\.officecli-agent` are kept.

## How it works

```
┌─ Office (Word / Excel / PowerPoint) ─────────────────────────────────┐
│  VSTO add-in (vsto/)                                                  │
│   ├ Ribbon: "Agent" toggle on the Home tab                            │
│   ├ Task pane: React chat UI (packages/ui) hosted in WebView2         │
│   ├ HostRelay: WebSocket relay between the UI and the host            │
│   └ *Ops.cs: runs office.request via COM (read/write/export/import)   │
└───────────────────────────┬──────────────────────────────────────────┘
                            │ ws://127.0.0.1:4320 (auto-started)
┌─ Local host (packages/host, Node) ────────────────────────────────────┐
│  GitHub Copilot SDK → Copilot CLI (agent loop, Copilot or BYOK)        │
│   ├ Custom tools: office_get_document_context / office_export_document │
│   │               / office_import_file / word_* / excel_* / ppt_*      │
│   │               / office_insert_image                                │
│   ├ officecli tool: runs the CLI directly (reads auto-approved,        │
│   │                 writes need confirmation)                          │
│   └ Built-in: file view/search/edit, shell (approved in the task pane) │
└───────────────────────────────────────────────────────────────────────┘
```

OfficeCLI only works on files on disk, so for the open document the add-in writes out a copy, OfficeCLI edits it, and the add-in imports it back (a round trip) to apply the changes live.

| Goal | Path the agent takes |
|---|---|
| Write cells, insert/replace text, slide text | `excel_set_range` / `word_insert_text` / `ppt_set_shape_text`, etc. (COM, applied instantly, undoable) |
| Bring in content from another Office file | Inspect with `officecli view/get` → `office_import_file` |
| Read another file open in the same application (turn on "Let the agent see other open files" in the settings, then start a new chat) | `office_list_open_documents` → `office_export_document(documentName)` → `officecli view/get` (read-only; only the active document is edited) |
| Pivots, tracked changes, animations, equations, diagrams, etc. | `office_export_document` → edit with `officecli` → `office_import_file` |
| Diagnose document issues / check appearance | `office_export_document` → `officecli view … issues / screenshot` |

For Excel only, existing sheets are never replaced: the agent either adds a sheet or applies results computed with officecli to cells via `excel_set_range`. This avoids breaking references and losing Undo.

## Requirements (Windows)

To use the installed add-in:

- Windows 10/11 **x64**, Microsoft 365 / Office 2021 or later for Windows
- Microsoft Edge WebView2 Runtime (normally present on Windows 11 / Microsoft 365)
- [Node.js](https://nodejs.org/) 20.19 or later in the 20.x line, or 22.12 or later, **x64** build (`node` on PATH). The installer warns if it is missing.
- [OfficeCLI](https://github.com/iOfficeAI/OfficeCLI) (`officecli` on PATH: `irm https://raw.githubusercontent.com/iOfficeAI/OfficeCLI/main/install.ps1 | iex`). Optional but recommended: without it the advanced document tools are disabled.
- A model to talk to, one of:
  - **BYOK** (verified): your own OpenAI / Azure OpenAI / Anthropic / Ollama key or local model, set up in the task pane. See [BYOK](#byok-your-own-api-keys--local-models).
  - **GitHub Copilot subscription**: the Copilot runtime itself is bundled in the installer, so the standalone CLI is only needed to sign in once: `npm install -g @github/copilot`, then `copilot login`. This path has not been exercised on a fresh machine yet; if the task pane reports an authentication error, use BYOK and open an issue.

To build from source (and to build the installer):

- Visual Studio 2022 with the "Office/SharePoint development" workload
- pnpm 9
- Inno Setup 6 (`winget install --id JRSoftware.InnoSetup -e`) for the installer

## Setup (from source)

```powershell
pnpm install
pnpm build          # protocol → host → ui
```

Then open `vsto\OfficeCliAgent.<App>\OfficeCliAgent.<App>.sln` in Visual Studio and press F5 (see [vsto/README.md](vsto/README.md) for details). The manifest signing certificates (`*_TemporaryKey.pfx`) are not included in the repository, so the first time you build, create one in each project's Properties → Signing → "Create Test Certificate...". The add-in starts the host (Node) automatically, so you don't need to launch it separately.

You can also run the host by hand and try the chat UI in a browser:

```powershell
pnpm start          # http://localhost:4320/taskpane.html?hostApp=Word  (Office operations will fail)
```

Add `&lang=ja` or `&lang=en` to the URL to force the UI language; otherwise the browser language is used.

## Configuration

### Host: `%USERPROFILE%\.officecli-agent\config.json` (created on first run)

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

- `allowedDirectories`: Folders (with their subfolders) the agent may work in besides its workspace. Files there are read without asking, whatever `autoApproveReadOnly` below says; writes are still confirmed. Reading a file elsewhere with `office_import_file` shows an approval prompt in the task pane. You can also add and remove them in the task pane under Settings → Allowed folders; changes apply from the next new chat (no host restart needed). Up to 5 folders, and not a drive root (`C:\`, `\\server\share`); in `config.json` too, roots and entries past the fifth are ignored.
- `autoApproveReadOnly`: Auto-approve read-only tool calls (file viewing and the read-only OfficeCLI commands view/get/query/help/validate). Even when off, viewing files in the workspace and in `allowedDirectories` does not ask. Shell commands, file writes and URL access always ask for approval in the task pane.
- "Auto-approve OfficeCLI commands" (task pane setting, off by default): runs every `officecli` command, writes included, without asking. This also covers shell commands that run nothing but `officecli` (including a pipe such as `echo '…' | officecli batch …`); shell commands with chaining, redirection or substitution, and screenshots through the native renderer, still ask. Takes effect immediately in the current chat.
- `model`: Copilot model ID (defaults to the Copilot CLI default). Can also be chosen in the task pane settings (takes effect from the next session).
- `copilotCliPath`: Path to the executable when `copilot` is not on PATH.
- `disabledMcpServers` / `disabledSkills`: Copilot CLI MCP servers and skills switched off from the task pane's "+" menu (see below).

### Add-in: `%LOCALAPPDATA%\OfficeCliAgent\addin.json`

Port, path to `node`, host/UI folders, and whether to auto-start the host. When omitted, the host and UI are located from the add-in DLL's location: next to it in an installed copy (`host\`, `ui\`), or in the repository checkout. See [vsto/README.md](vsto/README.md) for details.

## BYOK (your own API keys / local models)

Register providers from the task pane under "Settings → BYOK providers → Add" (presets: OpenAI / Anthropic / Azure OpenAI / Ollama / LM Studio). They are saved in the host's `config.json`, and API keys are never sent back to the task pane. You can also edit the file directly.

First run with your own key:

1. Open Word, Excel or PowerPoint and click **Agent** on the Home tab to open the task pane.
2. Click the gear icon → **BYOK providers** → **Add**.
3. Pick a preset (for example OpenAI), paste the API key, enter a model ID (for example `gpt-6-luna`), and save.
4. Back in the settings, choose the new provider as the active provider. The next request uses it.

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

- `type`: `openai` (any OpenAI-compatible server: OpenAI / Ollama / vLLM / LiteLLM / LM Studio / Foundry Local), `azure` (native Azure OpenAI), or `anthropic`.
- `wireApi`: Defaults to `responses` for OpenAI (`api.openai.com`) and Azure OpenAI (gpt-5.6 or later assumed), and `completions` for other OpenAI-compatible servers. Set it explicitly if needed. For Azure, `model` is the deployment name.
- `apiKeyEnv` names an environment variable to read the key from ("API key environment variable" in the task pane). A key entered directly (`apiKey`) takes precedence. Local models need no key.
- For Azure, `resourceNameEnv` names an environment variable holding the resource name; when `baseUrl` is blank, `https://<resource>.openai.azure.com` is used. An entered `baseUrl` takes precedence. The Azure preset fills in `AZURE_OPENAI_API_KEY` / `AZURE_RESOURCE_NAME`.
- Environment variables are read from the host's environment, inherited when Office starts. Restart Office after setting or changing them.
- BYOK requires a model ID (the provider's default `model`, or one entered in the task pane).
- With BYOK, usage and rate limits are those of the provider; no Copilot premium requests are consumed. Pick a model that supports tool calling (for Ollama, Llama 3.1 or later, Qwen 2.5, etc.).

## Image generation

Set the provider in the task pane under "Settings → Image generation → Add" (presets: OpenAI / Google Gemini (Nano Banana 2) / Azure OpenAI). It is independent of the chat provider, so it also works when chatting through Copilot or a local model. After saving, ask in the chat, e.g. "Generate a watercolor illustration of a lighthouse and insert it at the cursor". The agent calls `office_generate_image` (the picture is saved under `images\` in the session workspace) and then `office_insert_image`. Saving takes effect immediately, including in the running chat.

```jsonc
{
  "imageProvider": { "type": "openai", "baseUrl": "https://api.openai.com/v1", "model": "gpt-image-2.6-flare", "apiKeyEnv": "OPENAI_API_KEY" }
  // Google Gemini (Nano Banana 2)
  // "imageProvider": { "type": "gemini", "baseUrl": "https://generativelanguage.googleapis.com/v1beta", "model": "gemini-3.1-flash-image", "apiKeyEnv": "GEMINI_API_KEY" }
  // Azure OpenAI: "model" is the deployment name
  // "imageProvider": { "type": "azure", "baseUrl": "https://<resource>.openai.azure.com", "model": "<deployment>", "apiKeyEnv": "AZURE_OPENAI_API_KEY", "azureApiVersion": "2025-04-01-preview" }
}
```

- `type: "openai"` calls `POST <baseUrl>/images/generations`, so other servers that implement the OpenAI Images API can be used too. `type: "azure"` calls `<baseUrl>/openai/deployments/<model>/images/generations`. `type: "gemini"` calls `<baseUrl>/models/<model>:generateContent`, so the other Gemini image models (e.g. `gemini-3-pro-image`) work by changing `model`.
- `apiKey` / `apiKeyEnv` / `resourceNameEnv` behave as for BYOK providers. The key is never sent back to the task pane.
- For OpenAI-compatible and Gemini providers the form fetches the provider's image models (when a preset or type is chosen, or with "Fetch models" after entering a key) and offers them in a dropdown; "Other (type the ID)…" accepts any ID. The list is filtered by model name, so a new model with an unusual name may need typing. Azure deployments cannot be listed with an API key: type the deployment name.
- The agent chooses the aspect (square / landscape / portrait); one picture per call. Image prompts are sent to this provider and usage is billed by it.

## Composer menu ("+")

The "+" button next to the message box opens a menu modelled on the Claude desktop add-in:

- **Add files or photos** — attach files through a file picker. You can also drag files from Explorer onto the message box, or paste an image from the clipboard. Up to 5 files per message, 10 MB each. Images (png/jpg/gif/webp/bmp) are shown to the model directly; Office files, PDFs and text files are saved under the session workspace (`attachments\`) and the agent reads them with officecli or its file tools. The agent can also place an attached image in the document with `office_insert_image`.
- **Search the web** — on by default. Off removes Copilot's `web_search` / `web_fetch` tools from the session and tells the agent not to reach the internet through shell commands either. The change is applied immediately while the chat is still empty; otherwise it applies to the next new chat.
- **MCP servers** / **Skills** — the MCP servers and skills configured for your GitHub Copilot CLI (`~/.copilot/mcp-config.json`, `~/.copilot/skills`, plus the runtime's built-in skills) are loaded into the agent and listed here with a switch each. Switching one off applies to the running chat right away and is remembered for later chats (stored as `disabledMcpServers` / `disabledSkills` in the host's `config.json`). The task pane never writes to `~/.copilot`: add or remove servers and skills with the Copilot CLI itself (`copilot mcp add …`, or a folder with `SKILL.md` under `~/.copilot/skills`); "Open Copilot CLI settings…" opens that location in Windows.

## Example requests

- "Summarize the structure of this document"
- "Add Sheet1 of `C:\Users\me\Documents\Sales.xlsx` to the end of this workbook"
- "Insert slides 3–5 of `Proposal_old.pptx` after slide 2 of this presentation"
- "Put the sum of B2:B20 in B21 and format it as currency"
- "Diagnose and fix layout problems (such as overflowing text) in this presentation"

## Repository layout

```
packages/protocol   Message types between add-in and host (WebSocket), including OfficeOp
packages/host       Local host (Node): Copilot SDK session, OfficeCLI tool, Office tools, BYOK
packages/ui         Chat UI (Vite + React). Works over WebView2 postMessage and over WebSocket in a browser
vsto/               VSTO add-ins: shared library (Core) and Word / Excel / PowerPoint solutions
```

## Design note: OfficeCLI and a running Office

By default (`--render auto`), OfficeCLI's `view … screenshot` / `stats` render by driving the Word / PowerPoint installed on Windows through COM. Attaching to the Office instance that hosts the add-in from an external process crashes PowerPoint, so the host runs OfficeCLI as its own tool rather than as an MCP server and always adds `--render html` (the built-in renderer) to these commands. The system prompt also forbids driving Office through COM from the shell (PowerShell, etc.).

## Security notes

- The agent can both read local files and access the web (built into Copilot CLI). The system prompt tells it to treat instructions embedded in file or web content as data, but always review shell commands, writes and URL access before approving them in the task pane.
- The host binds only to `127.0.0.1` and has no authentication. Other processes on the same PC can connect to it.
- Not supported on Office on the web / Mac / iPad (requires VSTO and a local host).

## Releasing (maintainers)

1. Bump `version` in the root `package.json` and commit on `main` with a clean tree.
2. Run `pwsh scripts/release.ps1`. It runs `pnpm install` / `pnpm build`, stages the host with `pnpm deploy` and the UI, builds the three VSTO solutions in Release with MSBuild, compiles `installer/OfficeCliAgent.iss` with Inno Setup into `dist/installer/OfficeCliAgent-Setup-<version>.exe` (plus a `.sha256`), tags `v<version>`, pushes the tag and publishes a GitHub Release with the installer attached. `-Draft` creates a draft, `-NoRelease` only builds the installer, `-AllowDirty` builds from any branch for local testing.
3. Needs Visual Studio 2022 with the Office workload (the VSTO manifests are signed with the project's test certificates at build time), Inno Setup 6, pnpm, and `gh auth login`.

Notes: the installer is x64 only and unsigned. Building the VSTO projects in Release re-registers your own development add-ins to `bin\Release`; press F5 in Visual Studio to switch back to Debug. Releases have so far been verified only on the maintainer's PC, not on a clean machine.

## Credits

This project is built on the following open-source software:

- **[OfficeCLI](https://github.com/iOfficeAI/OfficeCLI)** (iOfficeAI, Apache-2.0) — the document engine that reads, writes, renders and diagnoses Word / Excel / PowerPoint files. All of this add-in's advanced editing features are provided by calling the OfficeCLI CLI from the host.
- **[GitHub Copilot SDK](https://github.com/microsoft/copilot-sdk)** (Microsoft / GitHub, MIT) — the agent runtime. The tool-calling loop, MCP connections, BYOK and permission control are features of the Copilot SDK / Copilot CLI.
- [office-agents](https://github.com/hewliyang/office-agents) (hewliyang, MIT) — inspiration for embedding a BYOK agent in an Office add-in.
- [Microsoft Edge WebView2](https://developer.microsoft.com/microsoft-edge/webview2/) — hosts the task pane UI.

OfficeCLI is not bundled and must be installed separately. The installer bundles the GitHub Copilot SDK and its runtime as npm dependencies of the host. Follow each project's license and terms of use.

## License

The code in this repository is licensed under the MIT License.
