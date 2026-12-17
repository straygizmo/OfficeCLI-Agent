import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { COPILOT_PROVIDER, DEFAULT_PORT, MAX_ALLOWED_DIRECTORIES, type ByokProviderInput, type ImageModelsQuery, type ImageProviderInput, type ImageProviderSummary, type ProviderSummary } from "@officecli-agent/protocol";

/** A BYOK provider as stored in config.json (includes the secret). */
export interface StoredProvider extends ByokProviderInput {
  /** Extra HTTP headers for the provider. */
  headers?: Record<string, string>;
}

/** The image generation provider as stored in config.json (includes the secret). */
export interface StoredImageProvider extends ImageProviderInput {
  /** Extra HTTP headers for the provider. */
  headers?: Record<string, string>;
}

export interface HostConfig {
  /** HTTPS/WSS port the task pane connects to. */
  port: number;
  /** Default provider: "copilot" or the name of an entry in `providers`. */
  defaultProvider: string;
  /** BYOK providers selectable from the task pane. */
  providers: StoredProvider[];
  /** Image generation provider behind the office_generate_image tool (the tool reports "not configured" when undefined). */
  imageProvider?: StoredImageProvider;
  /** Default Copilot model id (CLI default when undefined). */
  model?: string;
  /** Directories the agent may read/write on this PC, besides the workspace. */
  allowedDirectories: string[];
  /** Path to the officecli executable. */
  officecliPath: string;
  /** Path to the GitHub Copilot CLI executable (PATH lookup when undefined). */
  copilotCliPath?: string;
  /**
   * Serve over HTTPS/WSS using localhost.crt / localhost.key from `certDir`.
   * The VSTO add-in talks to the host over plain ws://127.0.0.1, so this is off by default.
   */
  tls: boolean;
  /** Folder containing localhost.crt / localhost.key (office-addin-dev-certs layout). */
  certDir: string;
  /** Root folder for per-session scratch files (exported documents etc.). */
  workspaceRoot: string;
  /** Auto-approve read-only tool calls (file reads, read-only MCP calls). */
  autoApproveReadOnly: boolean;
  /** Seconds to wait for the user to answer a permission prompt before denying. */
  permissionTimeoutSeconds: number;
  /** Also serve the built chat UI (packages/ui/dist) over HTTP for browser-based debugging. */
  serveTaskpane: boolean;
  /** Exit when no add-in has been connected for this many seconds (0 = run until killed). */
  idleExitSeconds: number;
  /** Copilot CLI MCP servers switched off from the task pane (names from mcp-config.json / plugins). */
  disabledMcpServers: string[];
  /** Skills switched off from the task pane (names as the runtime reports them). */
  disabledSkills: string[];
}

export const CONFIG_DIR = path.join(os.homedir(), ".officecli-agent");
export const CONFIG_FILE = path.join(CONFIG_DIR, "config.json");

const defaults: HostConfig = {
  port: DEFAULT_PORT,
  defaultProvider: COPILOT_PROVIDER,
  providers: [],
  allowedDirectories: [],
  officecliPath: "officecli",
  tls: false,
  certDir: path.join(os.homedir(), ".office-addin-dev-certs"),
  workspaceRoot: path.join(CONFIG_DIR, "workspace"),
  autoApproveReadOnly: true,
  permissionTimeoutSeconds: 180,
  serveTaskpane: false,
  idleExitSeconds: 0,
  disabledMcpServers: [],
  disabledSkills: [],
};

/** Command-line overrides: --port <n>, --tls / --no-tls, --serve-ui, --idle-exit <seconds>. */
export function parseArgs(argv: string[]): Partial<HostConfig> {
  const out: Partial<HostConfig> = {};
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === "--port" && argv[i + 1]) out.port = Number(argv[++i]);
    else if (a.startsWith("--port=")) out.port = Number(a.slice(7));
    else if (a === "--tls") out.tls = true;
    else if (a === "--no-tls") out.tls = false;
    else if (a === "--serve-ui") out.serveTaskpane = true;
    else if (a === "--idle-exit" && argv[i + 1]) out.idleExitSeconds = Number(argv[++i]);
    else if (a.startsWith("--idle-exit=")) out.idleExitSeconds = Number(a.slice(12));
  }
  return out;
}

export function loadConfig(overrides: Partial<HostConfig> = {}): HostConfig {
  let fileConfig: Partial<HostConfig> = {};
  if (fs.existsSync(CONFIG_FILE)) {
    try {
      fileConfig = JSON.parse(fs.readFileSync(CONFIG_FILE, "utf8")) as Partial<HostConfig>;
    } catch (err) {
      console.warn(`[config] failed to parse ${CONFIG_FILE}: ${(err as Error).message}`);
    }
  } else {
    fs.mkdirSync(CONFIG_DIR, { recursive: true });
    fs.writeFileSync(CONFIG_FILE, JSON.stringify(defaults, null, 2) + "\n");
  }
  const merged: HostConfig = { ...defaults, ...fileConfig, ...overrides };
  merged.allowedDirectories = sanitizeAllowedDirectories((Array.isArray(merged.allowedDirectories) ? merged.allowedDirectories : []).map(expandHome));
  merged.certDir = expandHome(merged.certDir);
  merged.workspaceRoot = expandHome(merged.workspaceRoot);
  merged.providers = Array.isArray(merged.providers) ? merged.providers : [];
  if (!merged.imageProvider || typeof merged.imageProvider !== "object") delete merged.imageProvider;
  merged.disabledMcpServers = Array.isArray(merged.disabledMcpServers) ? merged.disabledMcpServers : [];
  merged.disabledSkills = Array.isArray(merged.disabledSkills) ? merged.disabledSkills : [];
  fs.mkdirSync(merged.workspaceRoot, { recursive: true });
  return merged;
}

/** Persist the editable parts of the config (providers, default provider). */
export function saveConfig(config: HostConfig): void {
  fs.mkdirSync(CONFIG_DIR, { recursive: true });
  fs.writeFileSync(CONFIG_FILE, JSON.stringify(config, null, 2) + "\n", { mode: 0o600 });
}

function fromEnv(name: string | undefined): string | undefined {
  return (name && process.env[name]?.trim()) || undefined;
}

/** A key entered in the pane wins; otherwise the `apiKeyEnv` variable. */
export function resolveApiKey(provider: { apiKey?: string; apiKeyEnv?: string }): string | undefined {
  return provider.apiKey || fromEnv(provider.apiKeyEnv);
}

/** True when the base URL is unset or still the Azure preset's `<resource>` placeholder. */
function baseUrlMissing(baseUrl: string | undefined): boolean {
  return !baseUrl?.trim() || baseUrl.includes("<resource>");
}

/**
 * A base URL entered in the pane wins; for Azure without one, it is built from the
 * resource name in `resourceNameEnv` (https://<resource>.openai.azure.com).
 */
export function resolveBaseUrl(provider: { type: string; baseUrl: string; resourceNameEnv?: string }): string | undefined {
  if (!baseUrlMissing(provider.baseUrl)) return provider.baseUrl.trim();
  if (provider.type !== "azure") return undefined;
  const resource = fromEnv(provider.resourceNameEnv);
  return resource ? `https://${resource}.openai.azure.com` : undefined;
}

export function summarizeProviders(config: HostConfig): ProviderSummary[] {
  return [
    { name: COPILOT_PROVIDER, type: "copilot", model: config.model, hasApiKey: true },
    ...config.providers.map((p): ProviderSummary => ({
      name: p.name,
      type: p.type,
      baseUrl: p.baseUrl,
      model: p.model,
      azureApiVersion: p.azureApiVersion,
      apiKeyEnv: p.apiKeyEnv,
      resourceNameEnv: p.resourceNameEnv,
      hasApiKey: Boolean(resolveApiKey(p)),
      apiKeySource: p.apiKey ? "stored" : fromEnv(p.apiKeyEnv) ? "env" : undefined,
    })),
  ];
}

/** Add or update a BYOK provider from task-pane input. An omitted apiKey / *Env keeps the stored one. */
export function upsertProvider(config: HostConfig, input: ByokProviderInput): void {
  const name = input.name.trim();
  if (!name) throw new Error("Provider name is required.");
  if (name.toLowerCase() === COPILOT_PROVIDER) throw new Error(`'${COPILOT_PROVIDER}' is reserved.`);
  const existing = config.providers.find((p) => p.name === name);
  const baseUrl = input.baseUrl.trim();
  const resourceNameEnv = input.type === "azure" ? (input.resourceNameEnv ?? existing?.resourceNameEnv)?.trim() : "";
  if (baseUrl ? !/^https?:\/\//i.test(baseUrl) : !resourceNameEnv) {
    throw new Error("baseUrl must start with http:// or https:// (Azure: or set the resource name environment variable)");
  }

  const next: StoredProvider = {
    ...(existing ?? {}),
    name,
    type: input.type,
    baseUrl,
    model: input.model?.trim() || undefined,
    wireApi: input.wireApi,
    azureApiVersion: input.azureApiVersion?.trim() || undefined,
    modelProvider: input.modelProvider,
  };
  if (input.apiKey !== undefined) next.apiKey = input.apiKey.trim() || undefined;
  if (input.apiKeyEnv !== undefined) next.apiKeyEnv = input.apiKeyEnv.trim() || undefined;
  next.resourceNameEnv = resourceNameEnv || undefined;

  if (existing) Object.assign(existing, next);
  else config.providers.push(next);
  saveConfig(config);
}

export function deleteProvider(config: HostConfig, name: string): void {
  config.providers = config.providers.filter((p) => p.name !== name);
  if (config.defaultProvider === name) config.defaultProvider = COPILOT_PROVIDER;
  saveConfig(config);
}

/**
 * The image provider after applying task-pane input. An omitted apiKey / *Env keeps the stored one;
 * fields only editable in config.json (headers) are kept.
 */
export function mergeImageProvider(existing: StoredImageProvider | undefined, input: ImageProviderInput): StoredImageProvider {
  const model = input.model?.trim() ?? "";
  // An OpenAI-compatible server (e.g. a local one serving a single model) may go without a model id.
  if (!model && input.type !== "openai") throw new Error("An image model id is required.");
  const baseUrl = (input.baseUrl ?? "").trim();
  const resourceNameEnv = input.type === "azure" ? (input.resourceNameEnv ?? existing?.resourceNameEnv)?.trim() : "";
  if (baseUrl ? !/^https?:\/\//i.test(baseUrl) : !resourceNameEnv) {
    throw new Error("baseUrl must start with http:// or https:// (Azure: or set the resource name environment variable)");
  }
  const next: StoredImageProvider = {
    ...(existing ?? {}),
    type: input.type,
    baseUrl,
    model,
    azureApiVersion: input.azureApiVersion?.trim() || undefined,
  };
  if (input.apiKey !== undefined) next.apiKey = input.apiKey.trim() || undefined;
  if (input.apiKeyEnv !== undefined) next.apiKeyEnv = input.apiKeyEnv.trim() || undefined;
  next.resourceNameEnv = resourceNameEnv || undefined;
  return next;
}

/**
 * The provider to list models from, for the (unsaved) form values. The stored key, key variable and
 * headers are reused only for the stored type and base URL, so a stored key never goes to another endpoint.
 */
export function imageProviderForListing(stored: StoredImageProvider | undefined, query: ImageModelsQuery): StoredImageProvider {
  const baseUrl = (query.baseUrl ?? "").trim();
  const same = stored && stored.type === query.type && (stored.baseUrl ?? "").trim() === baseUrl ? stored : undefined;
  return {
    type: query.type,
    baseUrl,
    model: "",
    apiKey: query.apiKey?.trim() || same?.apiKey,
    apiKeyEnv: query.apiKeyEnv !== undefined ? query.apiKeyEnv.trim() || undefined : same?.apiKeyEnv,
    resourceNameEnv: query.resourceNameEnv?.trim() || undefined,
    headers: same?.headers,
  };
}

export function saveImageProvider(config: HostConfig, input: ImageProviderInput): void {
  config.imageProvider = mergeImageProvider(config.imageProvider, input);
  saveConfig(config);
}

export function deleteImageProvider(config: HostConfig): void {
  delete config.imageProvider;
  saveConfig(config);
}

export function summarizeImageProvider(config: HostConfig): ImageProviderSummary | undefined {
  const p = config.imageProvider;
  if (!p) return undefined;
  return {
    type: p.type,
    baseUrl: p.baseUrl,
    model: p.model,
    azureApiVersion: p.azureApiVersion,
    apiKeyEnv: p.apiKeyEnv,
    resourceNameEnv: p.resourceNameEnv,
    hasApiKey: Boolean(resolveApiKey(p)),
    apiKeySource: p.apiKey ? "stored" : fromEnv(p.apiKeyEnv) ? "env" : undefined,
  };
}

/** `list` with `name` present or absent, without duplicates, order kept. */
export function withName(list: string[], name: string, present: boolean): string[] {
  const without = list.filter((n) => n !== name);
  return present ? (list.includes(name) ? list : [...list, name]) : without;
}

export function setMcpServerEnabled(config: HostConfig, name: string, enabled: boolean): void {
  config.disabledMcpServers = withName(config.disabledMcpServers, name, !enabled);
  saveConfig(config);
}

export function setSkillEnabled(config: HostConfig, name: string, enabled: boolean): void {
  config.disabledSkills = withName(config.disabledSkills, name, !enabled);
  saveConfig(config);
}

/** Same folder on Windows: case-insensitive, without a trailing separator. */
function sameDir(a: string, b: string): boolean {
  const norm = (p: string) => path.resolve(p).replace(/[\\/]+$/, "").toLowerCase();
  return norm(a) === norm(b);
}

/** True for a drive or share root (C:\, \\server\share\): allowing it would open the whole drive. */
export function isRootDirectory(dir: string): boolean {
  const resolved = path.resolve(dir);
  return path.parse(resolved).root.replace(/[\\/]+$/, "").toLowerCase() === resolved.replace(/[\\/]+$/, "").toLowerCase();
}

const ALLOWED_DIRECTORY_MESSAGES = {
  notAbsolute: () => "Enter an absolute folder path, e.g. C:\\Users\\you\\Documents.",
  notFound: (detail?: string) => `Folder not found: ${detail}`,
  isRoot: (detail?: string) => `A drive root cannot be an allowed folder: ${detail}`,
  tooMany: () => `At most ${MAX_ALLOWED_DIRECTORIES} allowed folders.`,
};

/** A folder path the pane cannot add; `code` lets the pane word it in its own language. */
export class AllowedDirectoryError extends Error {
  constructor(
    readonly code: keyof typeof ALLOWED_DIRECTORY_MESSAGES,
    readonly detail?: string,
  ) {
    super(ALLOWED_DIRECTORY_MESSAGES[code](detail));
  }
}

/** config.json's allowed folders without drive roots and past the limit (both reported on the console). */
export function sanitizeAllowedDirectories(dirs: string[]): string[] {
  const kept: string[] = [];
  for (const dir of dirs) {
    if (typeof dir !== "string" || !dir.trim()) continue;
    if (isRootDirectory(dir)) console.warn(`[config] allowedDirectories: ignoring drive root ${dir}`);
    else if (kept.length >= MAX_ALLOWED_DIRECTORIES) console.warn(`[config] allowedDirectories: ignoring ${dir} (at most ${MAX_ALLOWED_DIRECTORIES})`);
    else kept.push(dir);
  }
  return kept;
}

/**
 * Add a folder the agent may read/write. The path must be absolute and name an existing folder.
 * A new array is assigned, so running sessions keep the list they started with; new chats use the new one.
 */
export function addAllowedDirectory(config: HostConfig, input: string): string {
  const raw = expandHome(input.trim().replace(/^"(.*)"$/, "$1"));
  if (!raw || !path.isAbsolute(raw)) throw new AllowedDirectoryError("notAbsolute");
  const dir = path.resolve(raw);
  let isDir = false;
  try {
    isDir = fs.statSync(dir).isDirectory();
  } catch {
    // reported below
  }
  if (!isDir) throw new AllowedDirectoryError("notFound", dir);
  if (isRootDirectory(dir)) throw new AllowedDirectoryError("isRoot", dir);
  const existing = config.allowedDirectories.find((d) => sameDir(d, dir));
  if (existing) return existing;
  if (config.allowedDirectories.length >= MAX_ALLOWED_DIRECTORIES) throw new AllowedDirectoryError("tooMany");
  config.allowedDirectories = [...config.allowedDirectories, dir];
  saveConfig(config);
  return dir;
}

export function removeAllowedDirectory(config: HostConfig, dir: string): void {
  config.allowedDirectories = config.allowedDirectories.filter((d) => !sameDir(d, dir));
  saveConfig(config);
}

/** The Copilot CLI's configuration directory (never written by this host). */
export function copilotHome(): string {
  return process.env.COPILOT_HOME || path.join(os.homedir(), ".copilot");
}

export function copilotMcpConfigPath(): string {
  return path.join(copilotHome(), "mcp-config.json");
}

export function copilotSkillsDir(): string {
  return path.join(copilotHome(), "skills");
}

export function expandHome(p: string): string {
  if (p.startsWith("~")) return path.join(os.homedir(), p.slice(1));
  return p;
}
