import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  COPILOT_PROVIDER,
  MAX_ALLOWED_DIRECTORIES,
  type AgentEvent,
  type AllowedDirectoryError,
  type AttachmentInput,
  type ByokProviderInput,
  type Catalog,
  type HostApp,
  type ImageModelsQuery,
  type ImageProviderInput,
  type ImageProviderSummary,
  type ModelSummary,
  type PermissionSummary,
  type ProviderSummary,
  type ServerMessage,
  type SessionSettings,
} from "@officecli-agent/protocol";
import { AttachmentChips } from "./AttachmentChips";
import { Markdown } from "./Markdown";
import { PlusMenu } from "./PlusMenu";
import { acceptFiles, makeThumbnail, mimeTypeOf, readAsBase64, type PendingAttachment, type ShownAttachment } from "./attachments";
import { ImageProviderEditor } from "./ImageProviderEditor";
import { ProviderEditor } from "./ProviderEditor";
import { Toggle } from "./Toggle";
import { HostClient, defaultHostUrl, isEmbeddedInWebView2, type ConnectionState } from "./host-client";
import { t } from "./i18n";

type ChatItem =
  | { id: string; role: "user"; text: string; attachments?: ShownAttachment[] }
  | { id: string; role: "assistant"; text: string; streaming: boolean }
  | { id: string; role: "tool"; toolName: string; args?: unknown; status: "running" | "ok" | "error"; output?: string; mcpServer?: string }
  | { id: string; role: "system"; text: string };

interface Props {
  hostApp: HostApp;
}

const SETTINGS_KEY = "officecli-agent.settings";
const HISTORY_KEY = "officecli-agent.history";
const HISTORY_LIMIT = 50;

/** A past conversation kept in this browser profile (the host does not remember it). */
interface HistoryEntry {
  id: string;
  title: string;
  updatedAt: number;
  items: ChatItem[];
}

function loadHistory(): HistoryEntry[] {
  try {
    const raw = localStorage.getItem(HISTORY_KEY);
    if (raw) return JSON.parse(raw) as HistoryEntry[];
  } catch {
    /* ignore */
  }
  return [];
}

function saveHistory(entries: HistoryEntry[]) {
  try {
    localStorage.setItem(HISTORY_KEY, JSON.stringify(entries));
  } catch {
    /* quota exceeded or storage disabled: history is best effort */
  }
}

function conversationTitle(items: ChatItem[]): string {
  const first = items.find((i) => i.role === "user");
  const text = first && first.role === "user" ? first.text.trim().replace(/\s+/g, " ") : "";
  return text.length > 60 ? `${text.slice(0, 60)}…` : text;
}

function formatTime(at: number): string {
  const d = new Date(at);
  const sameDay = new Date().toDateString() === d.toDateString();
  return sameDay ? d.toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" }) : d.toLocaleDateString();
}

function loadSettings(): { hostUrl: string; session: SessionSettings } {
  try {
    const raw = localStorage.getItem(SETTINGS_KEY);
    if (raw) return JSON.parse(raw) as { hostUrl: string; session: SessionSettings };
  } catch {
    /* ignore */
  }
  return { hostUrl: defaultHostUrl(), session: { provider: COPILOT_PROVIDER, autoApproveReadOnly: true } };
}

let counter = 0;
const nextId = () => `${Date.now()}-${counter++}`;

/** True when two settings differ in an option that only takes effect when a session starts. */
function sessionOptionsDiffer(a: SessionSettings, b: SessionSettings): boolean {
  return (
    (a.provider ?? COPILOT_PROVIDER) !== (b.provider ?? COPILOT_PROVIDER) ||
    (a.model ?? "") !== (b.model ?? "") ||
    (a.workAcrossOpenFiles ?? false) !== (b.workAcrossOpenFiles ?? false) ||
    (a.webSearch ?? true) !== (b.webSearch ?? true)
  );
}

function allowedDirErrorText(error: AllowedDirectoryError | undefined): string {
  if (!error) return "";
  switch (error.code) {
    case "notAbsolute":
      return t.allowedDirsNotAbsolute;
    case "notFound":
      return t.allowedDirsNotFound(error.detail ?? "");
    case "isRoot":
      return t.allowedDirsIsRoot(error.detail ?? "");
    case "tooMany":
      return t.allowedDirsLimit(MAX_ALLOWED_DIRECTORIES);
    default:
      return t.error(error.detail ?? "");
  }
}

export function App({ hostApp: initialHostApp }: Props) {
  // The add-in knows the real application; the host echoes it back in `ready`.
  const [hostApp, setHostApp] = useState<HostApp>(initialHostApp);
  const [hostBuild, setHostBuild] = useState("");
  const [state, setState] = useState<ConnectionState>("disconnected");
  const [items, setItems] = useState<ChatItem[]>([]);
  const [input, setInput] = useState("");
  const [busy, setBusy] = useState(false);
  const [models, setModels] = useState<ModelSummary[]>([]);
  const [providers, setProviders] = useState<ProviderSummary[]>([]);
  const [editingProvider, setEditingProvider] = useState<ProviderSummary | "new" | null>(null);
  const [imageProvider, setImageProvider] = useState<ImageProviderSummary | undefined>(undefined);
  const [editingImageProvider, setEditingImageProvider] = useState(false);
  const [settings, setSettings] = useState(loadSettings);
  const [permissions, setPermissions] = useState<PermissionSummary[]>([]);
  const [status, setStatus] = useState<string>("");
  const [info, setInfo] = useState<{ workspaceDir: string; officecliAvailable: boolean; allowedDirectories: string[] } | null>(null);
  const [catalog, setCatalog] = useState<Catalog | null>(null);
  // Folder path typed into the allowed-folders form, and the host's reason for refusing the last add.
  const [newDir, setNewDir] = useState("");
  const [dirError, setDirError] = useState("");
  const addingDirRef = useRef(false);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [pending, setPending] = useState<PendingAttachment[]>([]);
  const [dragOver, setDragOver] = useState(false);
  const [showSettings, setShowSettings] = useState(false);
  const [showHistory, setShowHistory] = useState(false);
  const [history, setHistory] = useState<HistoryEntry[]>(loadHistory);
  // Identity of the conversation on screen; a new chat gets a new id.
  const [conversationId, setConversationId] = useState(nextId);
  // Settings the current session was started with (edits apply only after a new chat).
  const [activeSession, setActiveSession] = useState<SessionSettings>(settings.session);
  const listRef = useRef<HTMLDivElement>(null);
  // Hosted tool progress is keyed by outputIndex within one response; bump per turn so rows never collide.
  const turnRef = useRef(0);
  const clientRef = useRef<HostClient | null>(null);
  const settingsRef = useRef(settings);
  settingsRef.current = settings;
  // Name of a BYOK provider just added; selected once the host confirms the save.
  const addedProviderRef = useRef<string | null>(null);

  // Model list requests from the image provider form, waiting for the host's answer.
  const modelRequestsRef = useRef(new Map<string, { resolve(models: string[]): void; reject(err: Error): void }>());
  const listImageModels = useCallback(
    (provider: ImageModelsQuery) =>
      new Promise<string[]>((resolve, reject) => {
        const requestId = nextId();
        modelRequestsRef.current.set(requestId, { resolve, reject });
        clientRef.current?.send({ type: "imageProvider.listModels", requestId, provider });
        window.setTimeout(() => {
          if (modelRequestsRef.current.delete(requestId)) reject(new Error("timeout"));
        }, 40_000);
      }),
    [],
  );

  const append = useCallback((item: ChatItem) => setItems((prev) => [...prev, item]), []);

  const handleEvent = useCallback((event: AgentEvent) => {
    switch (event.kind) {
      case "turn.start":
        turnRef.current += 1;
        setBusy(true);
        break;
      case "message.delta":
        setItems((prev) => {
          const idx = prev.findIndex((i) => i.id === event.messageId);
          if (idx === -1) return [...prev, { id: event.messageId, role: "assistant", text: event.text, streaming: true }];
          const copy = [...prev];
          const cur = copy[idx] as Extract<ChatItem, { role: "assistant" }>;
          copy[idx] = { ...cur, text: cur.text + event.text };
          return copy;
        });
        break;
      case "message":
        setItems((prev) => {
          const idx = prev.findIndex((i) => i.id === event.messageId);
          const item: ChatItem = { id: event.messageId, role: "assistant", text: event.text, streaming: false };
          if (idx === -1) return event.text ? [...prev, item] : prev;
          const copy = [...prev];
          copy[idx] = item;
          return copy;
        });
        break;
      case "tool.start":
        append({ id: event.toolCallId, role: "tool", toolName: event.toolName, args: event.args, status: "running", mcpServer: event.mcpServer });
        break;
      case "tool.complete":
        setItems((prev) =>
          prev.map((i) =>
            i.id === event.toolCallId && i.role === "tool"
              ? { ...i, status: event.success ? "ok" : "error", output: event.error ?? event.output }
              : i,
          ),
        );
        break;
      case "idle":
        setBusy(false);
        // A hosted search whose "completed" event never arrived must not spin forever.
        setItems((prev) => (prev.some((i) => i.role === "tool" && i.id.startsWith("server-tool-") && i.status === "running")
          ? prev.map((i) => (i.role === "tool" && i.id.startsWith("server-tool-") && i.status === "running" ? { ...i, status: "ok" } : i))
          : prev));
        break;
      case "server-tool":
        setItems((prev) => {
          const id = `server-tool-${turnRef.current}-${event.outputIndex}`;
          const status = event.status === "completed" ? "ok" : "running";
          const idx = prev.findIndex((i) => i.id === id);
          if (idx === -1) return [...prev, { id, role: "tool", toolName: t.searchingWeb, status }];
          const copy = [...prev];
          copy[idx] = { ...(copy[idx] as Extract<ChatItem, { role: "tool" }>), status };
          return copy;
        });
        break;
      case "error":
        setBusy(false);
        append({ id: nextId(), role: "system", text: t.error(event.message) });
        break;
      default:
        break;
    }
  }, [append]);

  const handleMessage = useCallback(
    (message: ServerMessage) => {
      switch (message.type) {
        case "ready":
          setHostApp(message.hostApp);
          setModels(message.models);
          setProviders(message.providers);
          setImageProvider(message.imageProvider);
          setInfo({ workspaceDir: message.workspaceDir, officecliAvailable: message.officecliAvailable, allowedDirectories: message.allowedDirectories });
          setStatus(message.officecliAvailable ? "" : t.officecliMissing);
          setHostBuild(message.hostBuild ?? "");
          setCatalog(message.catalog);
          break;
        case "catalog":
          setCatalog(message.catalog);
          break;
        case "allowedDirectories":
          setInfo((prev) => (prev ? { ...prev, allowedDirectories: message.allowedDirectories } : prev));
          setDirError(allowedDirErrorText(message.error));
          // Only the answer to an add clears the form; a removal leaves what is being typed.
          if (addingDirRef.current && !message.error) setNewDir("");
          addingDirRef.current = false;
          break;
        case "agent.event":
          handleEvent(message.event);
          break;
        case "permission.request":
          setPermissions((prev) => [...prev, message.permission]);
          break;
        case "providers": {
          setProviders(message.providers);
          setEditingProvider(null);
          const added = addedProviderRef.current;
          addedProviderRef.current = null;
          if (added && message.providers.some((p) => p.name === added)) {
            const session = { ...settingsRef.current.session, provider: added, model: undefined };
            settingsRef.current = { ...settingsRef.current, session };
            setSettings((s) => ({ ...s, session }));
            clientRef.current?.send({ type: "settings.update", settings: session });
          }
          break;
        }
        case "imageProvider":
          setImageProvider(message.imageProvider);
          setEditingImageProvider(false);
          break;
        case "imageProvider.models": {
          const waiting = modelRequestsRef.current.get(message.requestId);
          modelRequestsRef.current.delete(message.requestId);
          if (message.error) waiting?.reject(new Error(message.error));
          else waiting?.resolve(message.models);
          break;
        }
        case "status":
          setStatus(message.message);
          break;
        case "error":
          setBusy(false);
          append({ id: nextId(), role: "system", text: t.error(message.message) });
          break;
        default:
          break;
      }
    },
    [append, handleEvent],
  );

  useEffect(() => {
    const client = new HostClient(settings.hostUrl, initialHostApp, () => {
      const session = settingsRef.current.session;
      setActiveSession(session);
      return session;
    }, { onState: setState, onMessage: handleMessage });
    clientRef.current = client;
    client.connect();
    return () => client.stop();
    // Reconnect only when the host URL changes; session settings travel with the next hello.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [settings.hostUrl, initialHostApp]);

  useEffect(() => {
    localStorage.setItem(SETTINGS_KEY, JSON.stringify(settings));
  }, [settings]);

  // WebView2 navigates to a file dropped anywhere outside the composer's drop handler; swallow those drops.
  useEffect(() => {
    const block = (e: DragEvent) => {
      if (e.dataTransfer?.types.includes("Files")) e.preventDefault();
    };
    window.addEventListener("dragover", block);
    window.addEventListener("drop", block);
    return () => {
      window.removeEventListener("dragover", block);
      window.removeEventListener("drop", block);
    };
  }, []);

  useEffect(() => {
    listRef.current?.scrollTo({ top: listRef.current.scrollHeight });
  }, [items, permissions]);

  // Keep the conversation on screen in local history once the agent is idle (no writes per streamed delta).
  useEffect(() => {
    if (busy || !items.some((i) => i.role === "user")) return;
    const snapshot = items.map((i) => (i.role === "assistant" ? { ...i, streaming: false } : i));
    setHistory((prev) => {
      const entry: HistoryEntry = { id: conversationId, title: conversationTitle(snapshot), updatedAt: Date.now(), items: snapshot };
      const next = [entry, ...prev.filter((e) => e.id !== conversationId)].slice(0, HISTORY_LIMIT);
      saveHistory(next);
      return next;
    });
  }, [items, busy, conversationId]);

  const addFiles = (files: File[]) => {
    if (files.length === 0) return;
    const { next, error } = acceptFiles(pending, files);
    setPending(next);
    if (error) setStatus(error);
  };

  const removePending = (id: string) => {
    setPending((prev) => {
      const gone = prev.find((p) => p.id === id);
      if (gone?.previewUrl) URL.revokeObjectURL(gone.previewUrl);
      return prev.filter((p) => p.id !== id);
    });
  };

  const send = async () => {
    const text = input.trim();
    if ((!text && pending.length === 0) || state !== "ready") return;
    const files = pending;
    const attachments: AttachmentInput[] = [];
    const shown: ShownAttachment[] = [];
    try {
      for (const p of files) {
        attachments.push({ name: p.file.name, mimeType: mimeTypeOf(p.file), size: p.file.size, dataBase64: await readAsBase64(p.file) });
        shown.push({ name: p.file.name, mimeType: mimeTypeOf(p.file), size: p.file.size, thumbnail: await makeThumbnail(p.file) });
      }
    } catch (err) {
      // A dropped file that was moved or deleted since: keep the draft and the chips, tell the user.
      setStatus(t.attachmentReadFailed((err as Error).message));
      return;
    }
    for (const p of files) if (p.previewUrl) URL.revokeObjectURL(p.previewUrl);
    setPending([]);
    setInput("");
    setBusy(true);
    append({ id: nextId(), role: "user", text, attachments: shown.length ? shown : undefined });
    clientRef.current?.send({ type: "chat.send", text, attachments: attachments.length ? attachments : undefined });
  };

  const abort = () => clientRef.current?.send({ type: "chat.abort" });

  const startSession = (nextItems: ChatItem[], id: string) => {
    setItems(nextItems);
    setConversationId(id);
    setBusy(false);
    setPermissions([]);
    setShowHistory(false);
    // A new hello makes the host drop the old session and start one with the current settings.
    clientRef.current?.sendHello();
  };

  const newChat = () => startSession([], nextId());

  // Shows a past conversation again. The host session is fresh: the agent does not remember it.
  const openHistoryEntry = (entry: HistoryEntry) => {
    startSession(entry.items, entry.id);
    setStatus(t.historyRestoredNote);
  };

  const deleteHistoryEntry = (id: string) => {
    setHistory((prev) => {
      const next = prev.filter((e) => e.id !== id);
      saveHistory(next);
      return next;
    });
  };

  const clearHistory = () => {
    saveHistory([]);
    setHistory([]);
  };

  const answerPermission = (requestId: string, approved: boolean) => {
    clientRef.current?.send({ type: "permission.response", requestId, approved });
    setPermissions((prev) => prev.filter((p) => p.requestId !== requestId));
  };

  const updateSession = (patch: SessionSettings) => {
    const session = { ...settings.session, ...patch };
    setSettings({ ...settings, session });
    clientRef.current?.send({ type: "settings.update", settings: session });
  };

  // Web search is a session-creation option: live right away only while the chat is still empty.
  const setWebSearch = (next: boolean) => {
    const session = { ...settings.session, webSearch: next };
    setSettings({ ...settings, session });
    if (!items.some((i) => i.role === "user")) {
      setActiveSession(session);
      settingsRef.current = { ...settings, session };
      // The new settings are not in React state yet (no render has happened): pass them explicitly.
      clientRef.current?.sendHello(session);
    } else {
      clientRef.current?.send({ type: "settings.update", settings: session });
      setStatus(t.webSearchNextChat);
    }
  };

  // Leaving settings: start a session with the edited provider/model right away while the chat is
  // still empty; otherwise say they wait for the next chat. Either way the transient status goes.
  const closeSettings = () => {
    setShowSettings(false);
    const session = settingsRef.current.session;
    if (!sessionOptionsDiffer(session, activeSession)) {
      setStatus("");
    } else if (!items.some((i) => i.role === "user")) {
      setActiveSession(session);
      setStatus("");
      clientRef.current?.sendHello(session);
    } else {
      setStatus(t.sessionChangeNextChat);
    }
  };

  const setMcpEnabled = (name: string, enabled: boolean) => {
    clientRef.current?.send({ type: "mcp.setEnabled", name, enabled });
    setCatalog((c) => (c ? { ...c, mcpServers: c.mcpServers.map((s) => (s.name === name ? { ...s, enabled } : s)) } : c));
  };

  const setSkillEnabled = (name: string, enabled: boolean) => {
    clientRef.current?.send({ type: "skills.setEnabled", name, enabled });
    setCatalog((c) => (c ? { ...c, skills: c.skills.map((s) => (s.name === name ? { ...s, enabled } : s)) } : c));
  };

  const openPath = (p: string) => {
    if (!clientRef.current?.openPath(p)) setStatus(t.openPathHint(p));
  };

  const selectedProvider = providers.find((p) => p.name === (settings.session.provider ?? COPILOT_PROVIDER));
  const isCopilot = !selectedProvider || selectedProvider.type === "copilot";

  // The running session keeps its provider after it is deleted from the list: remember the last summary seen for it.
  const activeProviderRef = useRef<ProviderSummary | undefined>(undefined);
  const activeLabel = useMemo(() => {
    const name = activeSession.provider ?? COPILOT_PROVIDER;
    const listed = providers.find((p) => p.name === name);
    if (listed) activeProviderRef.current = listed;
    const provider = listed ?? (activeProviderRef.current?.name === name ? activeProviderRef.current : undefined);
    const copilot = name === COPILOT_PROVIDER || provider?.type === "copilot";
    const providerName = copilot ? "Copilot" : name;
    const modelId = activeSession.model ?? (copilot ? undefined : provider?.model);
    const modelName = copilot ? models.find((m) => m.id === modelId)?.name ?? modelId : modelId;
    return `${providerName} / ${modelName ?? t.defaultModelShort}`;
  }, [providers, models, activeSession]);

  const [stateLabel, stateTip] = useMemo(() => {
    switch (state) {
      case "ready":
        return [t.stateReady, t.stateReadyTip];
      case "connected":
        return [t.stateConnected, t.stateConnectedTip];
      case "connecting":
        return [t.stateConnecting, t.stateConnectingTip];
      default:
        return [t.stateDisconnected, isEmbeddedInWebView2() ? t.stateDisconnectedEmbeddedTip : t.stateDisconnectedBrowserTip];
    }
  }, [state]);

  return (
    <div className="app" data-host-app={hostApp}>
      <header className="topbar">
        <span className="active-model muted small" title={activeLabel}>
          {activeLabel}
        </span>
        <div className="actions">
          <span className={`badge ${state}`} title={stateTip}>
            {stateLabel}
          </span>
          <button
            onClick={() => {
              setShowHistory((s) => !s);
              if (showSettings) closeSettings();
            }}
            title={showHistory ? t.closeHistory : t.openHistory}
            aria-label={t.history}
            className={`icon${showHistory ? " active" : ""}`}
          >
            <svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
              <circle cx="12" cy="12" r="9" />
              <path d="M12 7.5V12l3 2" />
            </svg>
          </button>
          <button className="icon" onClick={newChat} title={t.newChatTitle} aria-label={t.newChat}>
            <svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
              <circle cx="12" cy="12" r="9" />
              <path d="M12 8.5v7M8.5 12h7" />
            </svg>
          </button>
          <button
            onClick={() => {
              if (showSettings) closeSettings();
              else setShowSettings(true);
              setShowHistory(false);
            }}
            title={showSettings ? t.closeSettings : t.openSettings}
            aria-label={t.settings}
            className={`icon${showSettings ? " active" : ""}`}
          >
            <svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
              <circle cx="12" cy="12" r="3" />
              <path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 0 1 0 2.83 2 2 0 0 1-2.83 0l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 0 1-2 2 2 2 0 0 1-2-2v-.09A1.65 1.65 0 0 0 9 19.4a1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 0 1-2.83 0 2 2 0 0 1 0-2.83l.06-.06a1.65 1.65 0 0 0 .33-1.82 1.65 1.65 0 0 0-1.51-1H3a2 2 0 0 1-2-2 2 2 0 0 1 2-2h.09A1.65 1.65 0 0 0 4.6 9a1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 0 1 0-2.83 2 2 0 0 1 2.83 0l.06.06a1.65 1.65 0 0 0 1.82.33H9a1.65 1.65 0 0 0 1-1.51V3a2 2 0 0 1 2-2 2 2 0 0 1 2 2v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 0 1 2.83 0 2 2 0 0 1 0 2.83l-.06.06a1.65 1.65 0 0 0-.33 1.82V9a1.65 1.65 0 0 0 1.51 1H21a2 2 0 0 1 2 2 2 2 0 0 1-2 2h-.09a1.65 1.65 0 0 0-1.51 1z" />
            </svg>
          </button>
        </div>
      </header>

      {showHistory && (
        <section className="history panel">
          <div className="panel-head">
            <button className="back" onClick={() => setShowHistory(false)} title={t.back} aria-label={t.back}>
              <svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
                <path d="M19 12H5M11 18l-6-6 6-6" />
              </svg>
            </button>
            <h2>{t.history}</h2>
            {history.length > 0 && (
              <button className="small-btn" onClick={clearHistory}>
                {t.clearHistory}
              </button>
            )}
          </div>
          {history.length === 0 ? (
            <p className="muted small history-empty">{t.historyEmpty}</p>
          ) : (
            <ul className="history-list">
              {history.map((entry) => (
                <li key={entry.id} className={`history-row${entry.id === conversationId ? " current" : ""}`}>
                  <button className="history-open" onClick={() => openHistoryEntry(entry)} title={entry.title}>
                    <span className="history-title">{entry.title || t.untitledChat}</span>
                    <span className="muted small">{formatTime(entry.updatedAt)}</span>
                  </button>
                  <button className="small-btn" onClick={() => deleteHistoryEntry(entry.id)} title={t.deleteChat} aria-label={t.deleteChat}>
                    ×
                  </button>
                </li>
              ))}
            </ul>
          )}
        </section>
      )}

      {showSettings && (
        <section className="settings panel">
          <div className="panel-head">
            <button className="back" onClick={closeSettings} title={t.back} aria-label={t.back}>
              <svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
                <path d="M19 12H5M11 18l-6-6 6-6" />
              </svg>
            </button>
            <h2>{t.settings}</h2>
          </div>
          {!clientRef.current?.embedded && (
            <label>
              {t.hostUrl}
              <input value={settings.hostUrl} onChange={(e) => setSettings({ ...settings, hostUrl: e.target.value })} />
            </label>
          )}
          <label>
            {t.provider}
            <select
              value={settings.session.provider ?? COPILOT_PROVIDER}
              onChange={(e) => updateSession({ provider: e.target.value, model: undefined })}
            >
              {providers.map((p) => (
                <option key={p.name} value={p.name}>
                  {p.type === "copilot" ? t.copilotProvider : `${p.name} — ${p.type}${p.hasApiKey ? "" : t.noApiKey}`}
                </option>
              ))}
            </select>
          </label>
          {isCopilot ? (
            <label>
              {t.model}
              <select value={settings.session.model ?? ""} onChange={(e) => updateSession({ model: e.target.value || undefined })}>
                <option value="">{t.defaultOption}</option>
                {models.map((m) => (
                  <option key={m.id} value={m.id}>
                    {m.name}
                  </option>
                ))}
              </select>
            </label>
          ) : (
            <label>
              {t.modelIdByok}
              <input
                value={settings.session.model ?? ""}
                placeholder={selectedProvider?.model ?? "gpt-6-luna / claude-sonnet-4.5 / llama3.1 …"}
                onChange={(e) => updateSession({ model: e.target.value || undefined })}
              />
            </label>
          )}
          <div className="provider-list">
            <div className="row-between">
              <span className="muted small">{t.byokProviders}</span>
              <button className="small-btn" onClick={() => setEditingProvider("new")}>
                {t.add}
              </button>
            </div>
            {providers
              .filter((p) => p.type !== "copilot")
              .map((p) => (
                <div key={p.name} className="provider-row">
                  <span>
                    <strong>{p.name}</strong> <span className="muted small">{p.type} · {p.baseUrl || (p.resourceNameEnv && `%${p.resourceNameEnv}%`)}</span>
                  </span>
                  <span>
                    <button className="small-btn" onClick={() => setEditingProvider(p)}>
                      {t.edit}
                    </button>
                    <button className="small-btn" onClick={() => clientRef.current?.send({ type: "provider.delete", name: p.name })}>
                      {t.delete}
                    </button>
                  </span>
                </div>
              ))}
            {editingProvider && (
              <ProviderEditor
                initial={editingProvider === "new" ? undefined : editingProvider}
                onCancel={() => setEditingProvider(null)}
                onSave={(input: ByokProviderInput) => {
                  if (editingProvider === "new") addedProviderRef.current = input.name;
                  clientRef.current?.send({ type: "provider.save", provider: input });
                }}
              />
            )}
          </div>
          <div className="provider-list">
            <div className="row-between">
              <span className="muted small">{t.imageGeneration}</span>
              {!imageProvider && (
                <button className="small-btn" onClick={() => setEditingImageProvider(true)}>
                  {t.add}
                </button>
              )}
            </div>
            {imageProvider ? (
              <div className="provider-row">
                <span>
                  <strong>{imageProvider.model || t.defaultModelShort}</strong>{" "}
                  <span className="muted small">
                    {imageProvider.type} · {imageProvider.baseUrl || (imageProvider.resourceNameEnv && `%${imageProvider.resourceNameEnv}%`)}
                    {imageProvider.hasApiKey ? "" : t.noApiKey}
                  </span>
                </span>
                <span>
                  <button className="small-btn" onClick={() => setEditingImageProvider(true)}>
                    {t.edit}
                  </button>
                  <button className="small-btn" onClick={() => clientRef.current?.send({ type: "imageProvider.delete" })}>
                    {t.delete}
                  </button>
                </span>
              </div>
            ) : (
              !editingImageProvider && <span className="muted small">{t.imageGenerationNone}</span>
            )}
            {editingImageProvider && (
              <ImageProviderEditor
                initial={imageProvider}
                listModels={listImageModels}
                onCancel={() => setEditingImageProvider(false)}
                onSave={(input: ImageProviderInput) => clientRef.current?.send({ type: "imageProvider.save", provider: input })}
              />
            )}
            <p className="muted small hint">{t.imageGenerationHint}</p>
          </div>
          {info && (
            <div className="provider-list">
              <span className="muted small">
                {t.allowedDirs} ({info.allowedDirectories.length}/{MAX_ALLOWED_DIRECTORIES})
              </span>
              {info.allowedDirectories.length === 0 && <span className="muted small">{t.allowedDirsNone}</span>}
              {info.allowedDirectories.map((dir) => (
                <div key={dir} className="provider-row">
                  <code className="dir-path" title={dir}>
                    <bdi dir="ltr">{dir}</bdi>
                  </code>
                  <span>
                    <button className="small-btn" onClick={() => openPath(dir)}>
                      {t.open}
                    </button>
                    <button className="small-btn" onClick={() => clientRef.current?.send({ type: "allowedDirectories.remove", path: dir })}>
                      {t.delete}
                    </button>
                  </span>
                </div>
              ))}
              {info.allowedDirectories.length >= MAX_ALLOWED_DIRECTORIES ? (
                <span className="muted small">{t.allowedDirsLimit(MAX_ALLOWED_DIRECTORIES)}</span>
              ) : (
                <form
                  className="dir-add"
                  onSubmit={(e) => {
                    e.preventDefault();
                    if (!newDir.trim()) return;
                    setDirError("");
                    addingDirRef.current = true;
                    clientRef.current?.send({ type: "allowedDirectories.add", path: newDir });
                  }}
                >
                  <input
                    value={newDir}
                    placeholder="C:\Users\…\Documents"
                    onChange={(e) => {
                      setNewDir(e.target.value);
                      setDirError("");
                    }}
                    aria-label={t.allowedDirsAdd}
                  />
                  <button type="submit" className="small-btn" disabled={!newDir.trim()}>
                    {t.add}
                  </button>
                </form>
              )}
              {dirError && <p className="small error-text">{dirError}</p>}
              <p className="muted small hint">{t.allowedDirsHint}</p>
            </div>
          )}
          <Toggle
            checked={settings.session.autoApproveReadOnly ?? true}
            onChange={(next) => updateSession({ autoApproveReadOnly: next })}
            label={t.autoApproveReadOnly}
          />
          <Toggle
            checked={settings.session.autoApproveOfficecli ?? false}
            onChange={(next) => updateSession({ autoApproveOfficecli: next })}
            label={t.autoApproveOfficecli}
          />
          <p className="muted small hint">{t.autoApproveOfficecliHint}</p>
          <Toggle
            checked={settings.session.workAcrossOpenFiles ?? false}
            onChange={(next) => updateSession({ workAcrossOpenFiles: next })}
            label={t.workAcrossOpenFiles}
          />
          <p className="muted small hint">{t.workAcrossOpenFilesHint[hostApp]}</p>
          {info && (
            <div className="info">
              <div>{t.workspaceDir}: <code>{info.workspaceDir}</code></div>
              <div>officecli: {info.officecliAvailable ? t.officecliAvailable : t.officecliNotFound}</div>
              <div>{t.hostBuild}: {hostBuild || t.unknown}</div>
              {catalog && (
                <>
                  <div>{t.copilotMcpConfig}: <code>{catalog.mcpConfigPath}</code></div>
                  <div>{t.copilotSkillsDir}: <code>{catalog.skillsDir}</code></div>
                </>
              )}
            </div>
          )}
          <p className="muted small">
            {t.settingsNote}
            <code>~/.officecli-agent/config.json</code>
            {t.settingsNoteSuffix}
          </p>
          <div className="reload-row">
            <button onClick={() => window.location.reload()} title={t.reloadTitle}>
              ↻ {t.reload}
            </button>
          </div>
          <p className="muted small credits">
            Powered by{" "}
            <a href="https://github.com/iOfficeAI/OfficeCLI" target="_blank" rel="noreferrer">OfficeCLI</a> (Apache-2.0) and{" "}
            <a href="https://github.com/microsoft/copilot-sdk" target="_blank" rel="noreferrer">GitHub Copilot SDK</a> (MIT).
          </p>
        </section>
      )}

      {status && <div className="status">{status}</div>}

      {!showSettings && !showHistory && (
      <>
      <main className="chat" ref={listRef}>
        {items.length === 0 && (
          <div className="empty">
            <p>{t.emptyIntro[hostApp]}</p>
            <ul>
              {t.examples[hostApp].map((example) => (
                <li key={example}>{example}</li>
              ))}
            </ul>
          </div>
        )}
        {items.map((item) => (
          <ChatRow key={item.id} item={item} />
        ))}
        {busy && !items.some((i) => i.role === "assistant" && i.streaming) && (
          <div className="msg assistant thinking" aria-label={t.waiting}>
            <span className="dots">
              <span />
              <span />
              <span />
            </span>
          </div>
        )}
        {permissions.map((p) => (
          <div key={p.requestId} className="permission">
            <div className="permission-title">{p.title}</div>
            <pre>{p.detail}</pre>
            <div className="permission-actions">
              <button className="primary" onClick={() => answerPermission(p.requestId, true)}>
                {t.allow}
              </button>
              <button onClick={() => answerPermission(p.requestId, false)}>{t.deny}</button>
            </div>
          </div>
        ))}
      </main>

      <footer
        className={`composer${dragOver ? " drop-active" : ""}`}
        onDragOver={(e) => {
          if (!e.dataTransfer.types.includes("Files")) return;
          e.preventDefault();
          if (state === "ready") setDragOver(true);
        }}
        onDragLeave={(e) => {
          if (!e.currentTarget.contains(e.relatedTarget as Node | null)) setDragOver(false);
        }}
        onDrop={(e) => {
          e.preventDefault();
          setDragOver(false);
          if (state === "ready") addFiles(Array.from(e.dataTransfer.files));
        }}
      >
        <input
          ref={fileInputRef}
          type="file"
          multiple
          hidden
          aria-hidden="true"
          tabIndex={-1}
          onChange={(e) => {
            addFiles(Array.from(e.target.files ?? []));
            e.target.value = "";
          }}
        />
        <div className="input-wrap">
          <AttachmentChips items={pending.map((p) => ({ id: p.id, name: p.file.name, size: p.file.size, previewUrl: p.previewUrl }))} onRemove={removePending} />
          <textarea
            value={input}
            placeholder={state === "ready" ? t.inputPlaceholder : t.inputDisabled}
            disabled={state !== "ready"}
            onChange={(e) => setInput(e.target.value)}
            onPaste={(e) => {
              const files = Array.from(e.clipboardData.items)
                .filter((it) => it.kind === "file" && it.type.startsWith("image/"))
                .map((it) => it.getAsFile())
                .filter((f): f is File => f !== null);
              if (files.length) {
                e.preventDefault();
                addFiles(files);
              }
            }}
            onKeyDown={(e) => {
              if (e.key === "Enter" && !e.shiftKey) {
                e.preventDefault();
                void send();
              }
            }}
            rows={4}
          />
          <div className="input-tools">
            <PlusMenu
              disabled={state !== "ready"}
              webSearch={settings.session.webSearch ?? true}
              onWebSearch={setWebSearch}
              catalog={catalog}
              onMcpToggle={setMcpEnabled}
              onSkillToggle={setSkillEnabled}
              onAddFiles={() => fileInputRef.current?.click()}
              onOpenPath={openPath}
            />
          </div>
          <div className="input-action">
            {busy ? (
              <button className="icon stop" onClick={abort} title={t.stop} aria-label={t.stop}>
                <svg viewBox="0 0 16 16" width="14" height="14" fill="currentColor" aria-hidden="true">
                  <rect x="3.5" y="3.5" width="9" height="9" rx="1.5" />
                </svg>
              </button>
            ) : (
              <button className="icon" onClick={() => void send()} disabled={state !== "ready" || (!input.trim() && pending.length === 0)} title={t.send} aria-label={t.send}>
                <svg viewBox="0 0 16 16" width="15" height="15" fill="currentColor" aria-hidden="true">
                  <path d="M1.7 2.2a.6.6 0 0 1 .8-.7l11.8 5.9a.7.7 0 0 1 0 1.2L2.5 14.5a.6.6 0 0 1-.8-.7L3 8.6h5.2a.6.6 0 0 0 0-1.2H3L1.7 2.2z" />
                </svg>
              </button>
            )}
          </div>
        </div>
      </footer>
      </>
      )}
    </div>
  );
}

function ChatRow({ item }: { item: ChatItem }) {
  const [open, setOpen] = useState(false);
  switch (item.role) {
    case "user":
      return (
        <div className="msg user">
          {item.text}
          {item.attachments && <AttachmentChips items={item.attachments} />}
        </div>
      );
    case "assistant":
      return (
        <div className={`msg assistant md${item.streaming ? " streaming" : ""}`}>
          <Markdown text={item.text} />
        </div>
      );
    case "system":
      return <div className="msg system">{item.text}</div>;
    case "tool": {
      const label = item.mcpServer && item.mcpServer !== item.toolName ? `${item.mcpServer}:${item.toolName}` : item.toolName;
      return (
        <div className={`tool ${item.status}`} onClick={() => setOpen((o) => !o)}>
          <span className="tool-icon">{item.status === "running" ? "⏳" : item.status === "ok" ? "✓" : "✗"}</span>
          <span className="tool-name">{label}</span>
          {open && (
            <pre className="tool-detail">
              {item.args !== undefined ? `args: ${JSON.stringify(item.args, null, 2)}\n` : ""}
              {item.output ? `\n${item.output}` : ""}
            </pre>
          )}
        </div>
      );
    }
  }
}
