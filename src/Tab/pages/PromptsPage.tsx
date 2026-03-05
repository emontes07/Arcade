import * as React from "react";
import {
  Body1,
  MessageBar,
  MessageBarBody,
  Title1,
} from "@fluentui/react-components";
import * as microsoftTeams from "@microsoft/teams-js";
import { PromptPreferences, PromptRecord, PromptSort } from "../models/prompt";
import { PROMPTS_SEED } from "../data/promptsSeed";
import { getAllAgents as getAllLocalAgents } from "../data/agentsStore";
import {
  addPrompt,
  deletePrompt as deletePromptFromStore,
  getAllPrompts,
  toggleSavePrompt,
  updatePromptUsage,
  updatePrompt as updatePromptInStore,
  upvotePrompt,
  seedPromptsIfEmpty,
  subscribePrompts,
} from "../data/promptsStore";
import { useCurrentUser } from "../hooks/useCurrentUser";
import { useAppSettings } from "../hooks/useAppSettings";
import PromptToolbar from "./prompts/PromptToolbar";
import PromptCard from "./prompts/PromptCard";
import PromptDetailsDialog from "./prompts/PromptDetailsDialog";
import PromptSubmitDialog from "./prompts/PromptSubmitDialog";
import PromptEmptyState from "./prompts/PromptEmptyState";
import { normalizeLabel, normalizeTag, normalizeTags } from "../../data/taxonomy";

const PREFERENCES_KEY = "adoptionArcade.prompts.filters.v1";
const SHAREPOINT_BOOKMARKS_KEY_PREFIX = "adoptionArcade.prompts.bookmarks.sharepoint.v1";
const ALL_APP_FILTER = "all";
const ALL_AGENT_FILTER = "all";
const OFFICIAL_FILTER_ALL = "all";
const OFFICIAL_FILTER_OFFICIAL = "official";
type OfficialFilter = typeof OFFICIAL_FILTER_ALL | typeof OFFICIAL_FILTER_OFFICIAL;
type AgentOption = { id: string; name: string; agentUrl?: string };

type SubmitForm = {
  app: string;
  agentId: string;
  agentName: string;
  agentUrl: string;
  team: string;
  title: string;
  promptText: string;
  tags: string[];
  customTagText: string;
  coverImageUrl: string;
  attachments: File[];
};

const DEFAULT_PREFS: PromptPreferences = {
  query: "",
  appFilter: ALL_APP_FILTER,
  agentFilter: ALL_AGENT_FILTER,
  teamFilter: "All",
  officialFilter: OFFICIAL_FILTER_ALL,
  sortBy: "popular",
};

const EMPTY_SUBMIT_FORM: SubmitForm = {
  app: "",
  agentId: "",
  agentName: "",
  agentUrl: "",
  team: "",
  title: "",
  promptText: "",
  tags: [],
  customTagText: "",
  coverImageUrl: "",
  attachments: [],
};

function normalize(value: string): string {
  return value.trim().toLowerCase();
}

function normalizeAppFilterValue(value: string): string {
  const normalized = normalizeLabel(value || "");
  return (normalized || "General").toLowerCase();
}

function normalizeAgentName(value: unknown): string {
  return normalizeLabel(typeof value === "string" ? value : String(value ?? ""));
}

function normalizeAgentOptionList(input: unknown): AgentOption[] {
  if (!Array.isArray(input)) return [];

  const seen = new Set<string>();
  const options: AgentOption[] = [];
  for (const item of input) {
    if (!item || typeof item !== "object") continue;
    const record = item as { id?: unknown; name?: unknown; agentUrl?: unknown };
    const id = (typeof record.id === "string" ? record.id : String(record.id ?? "")).trim();
    const name = normalizeAgentName(record.name);
    if (!id || !name) continue;
    const key = id.toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    options.push({
      id,
      name,
      agentUrl: typeof record.agentUrl === "string" ? record.agentUrl.trim() : "",
    });
  }

  return options.sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: "base" }));
}

function isPromptOwner(prompt: PromptRecord, currentUserUpn: string): boolean {
  const ownerUpn = (prompt.createdByUpn || "").trim().toLowerCase();
  const viewerUpn = (currentUserUpn || "").trim().toLowerCase();
  return !!ownerUpn && !!viewerUpn && ownerUpn === viewerUpn;
}

function hasSelectedCoverImage(prompt: Pick<PromptRecord, "coverImageUrl" | "coverImageSelected">): boolean {
  if (typeof prompt.coverImageSelected === "boolean") {
    return prompt.coverImageSelected;
  }
  return !!(prompt.coverImageUrl || "").trim();
}

function resolvePromptAuthor(author?: string, createdByName?: string, createdByUpn?: string): string {
  const candidates = [author, createdByName, createdByUpn]
    .map((value) => (typeof value === "string" ? value.trim() : ""));

  for (const candidate of candidates) {
    const key = candidate.toLowerCase();
    if (!candidate || key === "unknown" || key === "unknown@unknown") continue;
    return candidate;
  }

  return "Unknown";
}

function normalizePromptTagInputs(tags: unknown[]): string[] {
  return normalizeTags(
    (Array.isArray(tags) ? tags : [])
      .map((tag) => (typeof tag === "string" ? tag : String(tag ?? "")))
      .map((tag) => normalizeTag(tag))
  );
}

function toAgentValue(apiValue: unknown, formValue: string): string | undefined {
  const apiText = typeof apiValue === "string" ? apiValue.trim() : "";
  if (apiText) return apiText;
  const formText = (formValue || "").trim();
  return formText || undefined;
}

function loadPreferences(): PromptPreferences {
  try {
    const raw = localStorage.getItem(PREFERENCES_KEY);
    if (!raw) return DEFAULT_PREFS;
    const parsed = JSON.parse(raw) as Partial<PromptPreferences>;
    const sortBy: PromptSort =
      parsed.sortBy === "recent" || parsed.sortBy === "top" ? parsed.sortBy : "popular";
    const rawAppFilter = typeof parsed.appFilter === "string" ? parsed.appFilter : ALL_APP_FILTER;
    const rawAppFilterKey = rawAppFilter.trim().toLowerCase();
    const appFilter =
      rawAppFilter === ALL_APP_FILTER || rawAppFilterKey === "all" || rawAppFilterKey.startsWith("all ")
        ? ALL_APP_FILTER
        : normalizeAppFilterValue(rawAppFilter);
    const officialFilter: OfficialFilter =
      parsed.officialFilter === OFFICIAL_FILTER_OFFICIAL
        ? OFFICIAL_FILTER_OFFICIAL
        : OFFICIAL_FILTER_ALL;

    return {
      query: typeof parsed.query === "string" ? parsed.query : "",
      appFilter,
      agentFilter: typeof parsed.agentFilter === "string" ? parsed.agentFilter : ALL_AGENT_FILTER,
      teamFilter: typeof parsed.teamFilter === "string" ? parsed.teamFilter : "All",
      officialFilter,
      sortBy,
    };
  } catch {
    return DEFAULT_PREFS;
  }
}

function uid() {
  return crypto?.randomUUID?.() ?? `${Date.now()}-${Math.random()}`;
}

type ApiErrorPayload = {
  error?: string;
};

type ProviderMode = "local" | "sharepoint" | "unknown";
const SHAREPOINT_WRITE_ERROR_MESSAGE =
  "SharePoint write failed. Please try again. See console for details.";

function normalizeProviderMode(value: string | null): ProviderMode {
  const normalized = (value || "").trim().toLowerCase();
  if (normalized === "local" || normalized === "sharepoint") {
    return normalized;
  }
  return "unknown";
}

function isSharePointFailure(message: string): boolean {
  const normalized = message.trim().toLowerCase();
  if (!normalized) return false;
  return (
    normalized.includes("sharepoint") ||
    normalized.includes("m365 command failed") ||
    normalized.includes("site_url")
  );
}

function isUserCanceledShare(error: unknown): boolean {
  if (!error || typeof error !== "object") return false;

  const maybeError = error as { errorCode?: number; message?: string };
  if (maybeError.errorCode === microsoftTeams.ErrorCode.USER_ABORT) {
    return true;
  }

  const message = (maybeError.message || "").toLowerCase();
  return message.includes("abort") || message.includes("cancel");
}

function isNumericPromptId(value: string): boolean {
  return /^\d+$/.test((value || "").trim());
}

function getSharePointBookmarksKey(upn: string): string {
  const normalizedUpn = normalize(upn) || "unknown";
  return `${SHAREPOINT_BOOKMARKS_KEY_PREFIX}.${normalizedUpn}`;
}

function readSharePointBookmarkedPromptIds(upn: string): Set<string> {
  if (!upn.trim()) return new Set<string>();
  try {
    const raw = localStorage.getItem(getSharePointBookmarksKey(upn));
    if (!raw) return new Set<string>();
    const parsed = JSON.parse(raw) as unknown;
    if (!Array.isArray(parsed)) return new Set<string>();
    return new Set(
      parsed
        .map((item) => (typeof item === "string" ? item.trim() : ""))
        .filter((id) => id.length > 0)
    );
  } catch {
    return new Set<string>();
  }
}

function writeSharePointBookmarkedPromptIds(upn: string, promptIds: Set<string>): void {
  if (!upn.trim()) return;
  const next = Array.from(promptIds.values()).filter((id) => id.trim().length > 0);
  localStorage.setItem(getSharePointBookmarksKey(upn), JSON.stringify(next));
}

function migrateUnknownBookmarksToResolvedUser(upn: string): void {
  const resolvedKey = normalize(upn);
  if (!resolvedKey || resolvedKey === "unknown@unknown") return;

  const unknownBookmarks = readSharePointBookmarkedPromptIds("unknown@unknown");
  if (unknownBookmarks.size === 0) return;

  const resolvedBookmarks = readSharePointBookmarkedPromptIds(upn);
  const merged = new Set<string>([...resolvedBookmarks, ...unknownBookmarks]);
  writeSharePointBookmarkedPromptIds(upn, merged);
  localStorage.removeItem(getSharePointBookmarksKey("unknown@unknown"));
}

function mergeSavedStateForUser(prompt: PromptRecord, userUpn: string, shouldBeSaved: boolean): PromptRecord {
  const currentSaved = Array.isArray(prompt.savedByUpns) ? prompt.savedByUpns : [];
  const normalizedUser = normalize(userUpn);
  const withoutUser = currentSaved.filter((upn) => normalize(upn) !== normalizedUser);
  return {
    ...prompt,
    savedByUpns: shouldBeSaved ? [...withoutUser, userUpn] : withoutUser,
  };
}

function applySharePointBookmarks(prompts: PromptRecord[], userUpn: string): PromptRecord[] {
  const bookmarkedIds = readSharePointBookmarkedPromptIds(userUpn);
  return prompts.map((prompt) => mergeSavedStateForUser(prompt, userUpn, bookmarkedIds.has(prompt.id)));
}

export default function PromptsPage() {
  const preferences = React.useMemo(loadPreferences, []);
  const currentUser = useCurrentUser();
  const { settings: appSettings } = useAppSettings();

  const [query, setQuery] = React.useState(preferences.query);
  const [debouncedQuery, setDebouncedQuery] = React.useState(preferences.query);
  const [appFilter, setAppFilter] = React.useState(preferences.appFilter);
  const [agentFilter, setAgentFilter] = React.useState(preferences.agentFilter);
  const [teamFilter, setTeamFilter] = React.useState(preferences.teamFilter);
  const [officialFilter, setOfficialFilter] = React.useState<OfficialFilter>(preferences.officialFilter);
  const [sortBy, setSortBy] = React.useState<PromptSort>(preferences.sortBy);

  const [prompts, setPrompts] = React.useState<PromptRecord[]>([]);
  const [selectedPrompt, setSelectedPrompt] = React.useState<PromptRecord | null>(null);
  const [statusMessage, setStatusMessage] = React.useState<string | null>(null);
  const [statusIntent, setStatusIntent] = React.useState<"success" | "error">("success");
  const [dataProviderMode, setDataProviderMode] = React.useState<ProviderMode>("unknown");
  const [isAdmin, setIsAdmin] = React.useState(false);
  const [agents, setAgents] = React.useState<AgentOption[]>([]);
  const [officialTogglePromptId, setOfficialTogglePromptId] = React.useState<string | null>(null);
  const [showSubmit, setShowSubmit] = React.useState(false);
  const [submitMode, setSubmitMode] = React.useState<"create" | "edit">("create");
  const [editingPromptId, setEditingPromptId] = React.useState<string | null>(null);
  const [submitForm, setSubmitForm] = React.useState<SubmitForm>(EMPTY_SUBMIT_FORM);

  function upsertPromptInState(nextPrompt: PromptRecord) {
    setPrompts((current) => {
      const index = current.findIndex((item) => item.id === nextPrompt.id);
      if (index < 0) return [nextPrompt, ...current];
      const next = current.slice();
      next[index] = nextPrompt;
      return next;
    });
  }

  function removePromptFromState(promptId: string) {
    setPrompts((current) => current.filter((item) => item.id !== promptId));
  }

  async function reloadPromptsFromServer(preferredMode?: ProviderMode) {
    const response = await fetch("/api/prompts");
    const modeFromHeader = normalizeProviderMode(response.headers.get("x-data-provider"));
    const resolvedMode = modeFromHeader !== "unknown" ? modeFromHeader : preferredMode ?? "unknown";
    if (modeFromHeader !== "unknown" && modeFromHeader !== dataProviderMode) {
      setDataProviderMode(modeFromHeader);
    }

    if (!response.ok) {
      const payload = (await response.json().catch(() => null)) as ApiErrorPayload | null;
      const responseError = payload && typeof payload.error === "string" ? payload.error : "Failed to load prompts.";
      throw new Error(responseError);
    }

    const payload = (await response.json().catch(() => null)) as PromptRecord[] | ApiErrorPayload | null;
    const apiPrompts = Array.isArray(payload) ? payload : [];
    const mapped = apiPrompts.map((apiPrompt) =>
      toLocalPromptRecord(
        apiPrompt,
        {
          app: apiPrompt.app || "",
          agentId: apiPrompt.agentId || "",
          agentName: apiPrompt.agentName || "",
          agentUrl: apiPrompt.agentUrl || "",
          team: apiPrompt.team || "",
          title: apiPrompt.title || "",
          promptText: apiPrompt.promptText || apiPrompt.text || "",
          tags: apiPrompt.tags || [],
          customTagText: "",
          coverImageUrl: apiPrompt.coverImageUrl || "",
          attachments: [],
        }
      )
    );

    const normalizedPrompts =
      resolvedMode === "sharepoint"
        ? mapped.filter((prompt) => isNumericPromptId(prompt.id))
        : mapped;

    setPrompts(
      resolvedMode === "sharepoint"
        ? applySharePointBookmarks(normalizedPrompts, currentUser.upn)
        : normalizedPrompts
    );
  }

  React.useEffect(() => {
    let cancelled = false;

    async function loadProviderMode() {
      try {
        const response = await fetch("/api/config");
        let mode: ProviderMode = "unknown";
        if (response.ok) {
          const payload = (await response.json().catch(() => null)) as { dataProvider?: string } | null;
          mode = normalizeProviderMode(payload?.dataProvider ?? null);
        }
        if (mode === "unknown") {
          const probe = await fetch("/api/prompts");
          mode = normalizeProviderMode(probe.headers.get("x-data-provider"));
        }
        if (!cancelled && mode !== "unknown") {
          setDataProviderMode(mode);
        }
      } catch {
        // Best effort mode detection; routes also return x-data-provider headers.
      }
    }

    void loadProviderMode();
    return () => {
      cancelled = true;
    };
  }, []);

  React.useEffect(() => {
    let isActive = true;

    async function loadAgentsForSelection() {
      const localAgentOptions = getAllLocalAgents().map((agent) => ({
        id: agent.id,
        name: agent.name,
        agentUrl: agent.agentUrl,
      }));

      try {
        const response = await fetch("/api/agents");
        if (!response.ok) {
          if (isActive) {
            setAgents(normalizeAgentOptionList(localAgentOptions));
          }
          return;
        }
        const payload = (await response.json().catch(() => null)) as unknown;
        if (!isActive) return;
        setAgents(normalizeAgentOptionList([...(Array.isArray(payload) ? payload : []), ...localAgentOptions]));
      } catch {
        if (isActive) {
          setAgents(normalizeAgentOptionList(localAgentOptions));
        }
      }
    }

    void loadAgentsForSelection();
    return () => {
      isActive = false;
    };
  }, []);

  React.useEffect(() => {
    let isActive = true;
    let unsubscribe: (() => void) | undefined;

    async function loadPromptsForMode() {
      setSelectedPrompt(null);
      if (dataProviderMode === "sharepoint") {
        try {
          await reloadPromptsFromServer("sharepoint");
        } catch (error) {
          if (!isActive) return;
          setPrompts([]);
          setStatusMessage(error instanceof Error ? error.message : "Could not load prompts.");
          setStatusIntent("error");
        }
        return;
      }

      if (dataProviderMode === "local") {
        seedPromptsIfEmpty(PROMPTS_SEED);
        if (!isActive) return;
        setPrompts(getAllPrompts());
        unsubscribe = subscribePrompts(() => setPrompts(getAllPrompts()));
        return;
      }

      setPrompts([]);
    }

    void loadPromptsForMode();
    return () => {
      isActive = false;
      if (unsubscribe) unsubscribe();
    };
  }, [dataProviderMode]);

  React.useEffect(() => {
    if (dataProviderMode !== "sharepoint") return;
    const currentUpn = (currentUser.upn || "").trim();
    if (!currentUpn) return;

    migrateUnknownBookmarksToResolvedUser(currentUpn);
    setPrompts((current) => applySharePointBookmarks(current, currentUpn));
  }, [currentUser.upn, dataProviderMode]);

  React.useEffect(() => {
    let isActive = true;

    async function loadAdminStatus() {
      try {
        const response = await fetch("/api/me", {
          headers: {
            "x-user-upn": currentUser.upn,
            "x-user-name": currentUser.name,
          },
        });
        if (!response.ok || !isActive) return;
        const payload = (await response.json().catch(() => null)) as { isAdmin?: unknown } | null;
        if (isActive) {
          setIsAdmin(payload?.isAdmin === true);
        }
      } catch {
        if (isActive) {
          setIsAdmin(false);
        }
      }
    }

    void loadAdminStatus();
    return () => {
      isActive = false;
    };
  }, [currentUser.name, currentUser.upn]);

  React.useEffect(() => {
    const timeoutId = window.setTimeout(() => setDebouncedQuery(query), 200);
    return () => window.clearTimeout(timeoutId);
  }, [query]);

  React.useEffect(() => {
    const next: PromptPreferences = { query, appFilter, agentFilter, teamFilter, officialFilter, sortBy };
    localStorage.setItem(PREFERENCES_KEY, JSON.stringify(next));
  }, [query, appFilter, agentFilter, teamFilter, officialFilter, sortBy]);

  React.useEffect(() => {
    if (!statusMessage) return;
    const timeoutId = window.setTimeout(() => setStatusMessage(null), statusIntent === "error" ? 9000 : 3200);
    return () => window.clearTimeout(timeoutId);
  }, [statusMessage, statusIntent]);

  React.useEffect(() => {
    if (!selectedPrompt) return;
    const refreshed = prompts.find((prompt) => prompt.id === selectedPrompt.id) || null;
    if (!refreshed) {
      setSelectedPrompt(null);
      return;
    }
    if (refreshed !== selectedPrompt) {
      setSelectedPrompt(refreshed);
    }
  }, [prompts, selectedPrompt]);

  const apps = React.useMemo(
    () => {
      const configuredApps = Array.isArray(appSettings.apps) && appSettings.apps.length > 0
        ? appSettings.apps
        : ["General"];
      const normalizedOptions = configuredApps.map((app) => ({
        value: normalizeAppFilterValue(app),
        label: normalizeLabel(app) || "General",
      }));
      return [
        { value: ALL_APP_FILTER, label: "All apps" },
        ...normalizedOptions,
      ];
    },
    [appSettings.apps]
  );
  const promptsForDisplay = React.useMemo(
    () => (dataProviderMode === "sharepoint" ? prompts.filter((prompt) => isNumericPromptId(prompt.id)) : prompts),
    [prompts, dataProviderMode]
  );
  const agentFilterOptions = React.useMemo(() => {
    const fromPrompts = promptsForDisplay
      .map((prompt) => ({ id: (prompt.agentId || "").trim(), name: (prompt.agentName || "").trim() }))
      .filter((agent) => !!agent.id && !!agent.name);
    const merged = normalizeAgentOptionList([
      ...agents,
      ...fromPrompts,
    ]);
    return [
      { value: ALL_AGENT_FILTER, label: "All agents" },
      ...merged.map((agent) => ({ value: agent.id, label: agent.name })),
    ];
  }, [agents, promptsForDisplay]);
  const teams = React.useMemo(
    () => ["All", ...Array.from(new Set(promptsForDisplay.map((prompt) => prompt.team))).sort()],
    [promptsForDisplay]
  );
  React.useEffect(() => {
    if (agentFilter === ALL_AGENT_FILTER) return;
    const exists = agentFilterOptions.some((agent) => agent.value === agentFilter);
    if (!exists) {
      setAgentFilter(ALL_AGENT_FILTER);
    }
  }, [agentFilter, agentFilterOptions]);
  const suggestedTags = React.useMemo(() => {
    const tags = promptsForDisplay.flatMap((prompt) => prompt.tags || []);
    return normalizeTags(tags).sort((a, b) => a.localeCompare(b, undefined, { sensitivity: "base" }));
  }, [promptsForDisplay]);

  const filtered = React.useMemo(() => {
    const q = normalize(debouncedQuery);
    let items = promptsForDisplay.slice();

    if (appFilter !== ALL_APP_FILTER) {
      items = items.filter((item) => normalizeAppFilterValue(item.app) === appFilter);
    }

    if (agentFilter !== ALL_AGENT_FILTER) {
      items = items.filter((item) => (item.agentId || "").trim() === agentFilter);
    }

    if (teamFilter !== "All") {
      items = items.filter((item) => item.team === teamFilter);
    }

    if (officialFilter === OFFICIAL_FILTER_OFFICIAL) {
      items = items.filter((item) => !!item.isOfficial);
    }

    if (q) {
      items = items.filter((item) =>
        normalize([
          item.title,
          item.text,
          item.tags.join(" "),
          item.app,
          item.team,
          item.author,
          item.agentName || "",
        ].join(" ")).includes(q)
      );
    }

    if (sortBy === "recent") {
      items.sort((a, b) => b.createdAt.localeCompare(a.createdAt));
      return items;
    }

    if (sortBy === "top") {
      items.sort((a, b) => b.votes - a.votes || b.updatedAt.localeCompare(a.updatedAt));
      return items;
    }

    items.sort((a, b) => b.usage - a.usage || b.updatedAt.localeCompare(a.updatedAt));
    return items;
  }, [promptsForDisplay, appFilter, agentFilter, teamFilter, officialFilter, debouncedQuery, sortBy]);

  function clearFilters() {
    setQuery("");
    setAppFilter(ALL_APP_FILTER);
    setAgentFilter(ALL_AGENT_FILTER);
    setTeamFilter("All");
    setOfficialFilter(OFFICIAL_FILTER_ALL);
    setSortBy("popular");
  }

  async function copyToClipboard(value: string): Promise<boolean> {
    if (!navigator.clipboard) return false;
    try {
      await navigator.clipboard.writeText(value);
      return true;
    } catch {
      return false;
    }
  }

  async function copyPrompt(prompt: PromptRecord) {
    if (dataProviderMode === "sharepoint" && !isNumericPromptId(prompt.id)) {
      setStatusMessage("This prompt is not backed by SharePoint. Refresh or re-create it.");
      setStatusIntent("error");
      return;
    }

    const copied = await copyToClipboard(prompt.text);
    if (!copied) {
      setStatusMessage("Clipboard is unavailable in this context.");
      setStatusIntent("error");
      return;
    }

    let providerModeFromResponse: ProviderMode = "unknown";
    let copyWriteFailed = false;
    try {
      const response = await fetch(`/api/prompts/${encodeURIComponent(prompt.id)}/usage`, {
        method: "POST",
      });
      providerModeFromResponse = normalizeProviderMode(response.headers.get("x-data-provider"));
      if (providerModeFromResponse !== "unknown") {
        setDataProviderMode(providerModeFromResponse);
      }

      const payload = (await response.json().catch(() => null)) as PromptRecord | ApiErrorPayload | null;
      if (!response.ok) {
        const responseError =
          payload && typeof payload === "object" && "error" in payload && typeof payload.error === "string"
            ? payload.error
            : "";
        console.error("Prompt usage increment failed", {
          status: response.status,
          providerMode: providerModeFromResponse,
          error: responseError,
          payload,
          promptId: prompt.id,
        });
        setStatusMessage(
          providerModeFromResponse === "sharepoint" || isSharePointFailure(responseError)
            ? SHAREPOINT_WRITE_ERROR_MESSAGE
            : "Copied prompt, but could not update usage right now."
        );
        setStatusIntent("error");
        return;
      }

      if (payload && typeof payload === "object" && !Array.isArray(payload) && "id" in payload) {
        const updatedPrompt = toLocalPromptRecord(
          payload as PromptRecord,
          {
            app: prompt.app,
            agentId: prompt.agentId || "",
            agentName: prompt.agentName || "",
            agentUrl: prompt.agentUrl || "",
            team: prompt.team,
            title: prompt.title,
            promptText: prompt.text,
            tags: prompt.tags || [],
            customTagText: "",
            coverImageUrl: prompt.coverImageUrl || "",
            attachments: [],
          },
          prompt
        );
        if (providerModeFromResponse === "sharepoint" || dataProviderMode === "sharepoint") {
          upsertPromptInState(updatedPrompt);
        } else {
          updatePromptInStore(updatedPrompt);
        }
      } else {
        if (providerModeFromResponse === "sharepoint" || dataProviderMode === "sharepoint") {
          upsertPromptInState({ ...prompt, usage: Math.max(0, prompt.usage + 1) });
        } else {
          updatePromptUsage(prompt.id, 1);
        }
      }
    } catch (error) {
      console.error("Prompt usage increment failed", {
        error,
        promptId: prompt.id,
      });
      copyWriteFailed = true;
      if (dataProviderMode !== "sharepoint") {
        updatePromptUsage(prompt.id, 1);
      }
    }
    if (copyWriteFailed) {
      setStatusMessage(
        dataProviderMode === "sharepoint" || providerModeFromResponse === "sharepoint"
          ? SHAREPOINT_WRITE_ERROR_MESSAGE
          : "Copied prompt, but could not update usage right now."
      );
      setStatusIntent("error");
      return;
    }
    setStatusMessage("Copied prompt to clipboard.");
    setStatusIntent("success");
  }

  async function sharePrompt(prompt: PromptRecord) {
    const shareText = `Prompt: ${prompt.title}\n\n${prompt.text}`;
    const shareUrl = typeof window !== "undefined" ? window.location.href : "https://teams.microsoft.com";

    try {
      await microsoftTeams.app.initialize();
      if (microsoftTeams.sharing.isSupported()) {
        await microsoftTeams.sharing.shareWebContent({
          content: [{ type: "URL", url: shareUrl, message: shareText, preview: false }],
        });
        setStatusMessage("Opened Teams share dialog.");
        setStatusIntent("success");
        return;
      }
    } catch (error: unknown) {
      if (isUserCanceledShare(error)) {
        return;
      }
      // Fall through to clipboard fallback when share is truly unavailable.
    }

    const copied = await copyToClipboard(shareText);
    setStatusMessage(
      copied
        ? "Teams share unavailable. Copied share text to clipboard."
        : "Teams share and clipboard are unavailable in this context."
    );
    setStatusIntent(copied ? "success" : "error");
  }

  function upvote(prompt: PromptRecord) {
    if (dataProviderMode === "sharepoint" && !isNumericPromptId(prompt.id)) {
      setStatusMessage("This prompt is not backed by SharePoint. Refresh or re-create it.");
      setStatusIntent("error");
      return;
    }

    void (async () => {
      try {
        const response = await fetch(`/api/prompts/${encodeURIComponent(prompt.id)}/vote`, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ voterUpn: currentUser.upn }),
        });
        const providerModeFromResponse = normalizeProviderMode(response.headers.get("x-data-provider"));
        if (providerModeFromResponse !== "unknown") {
          setDataProviderMode(providerModeFromResponse);
        }

        const payload = (await response.json().catch(() => null)) as PromptRecord | ApiErrorPayload | null;
        if (!response.ok) {
          const responseError =
            payload && typeof payload === "object" && "error" in payload && typeof payload.error === "string"
              ? payload.error
              : "";
          console.error("Prompt vote failed", {
            status: response.status,
            providerMode: providerModeFromResponse,
            error: responseError,
            payload,
            promptId: prompt.id,
            voterUpn: currentUser.upn,
          });
          setStatusMessage(
            providerModeFromResponse === "sharepoint" || isSharePointFailure(responseError)
              ? SHAREPOINT_WRITE_ERROR_MESSAGE
              : "Could not upvote this prompt."
          );
          setStatusIntent("error");
          return;
        }

        if (!payload || typeof payload !== "object" || Array.isArray(payload) || !("id" in payload)) {
          setStatusMessage("Could not upvote this prompt.");
          setStatusIntent("error");
          return;
        }

        const updatedPrompt = toLocalPromptRecord(
          payload as PromptRecord,
          {
            app: prompt.app,
            agentId: prompt.agentId || "",
            agentName: prompt.agentName || "",
            agentUrl: prompt.agentUrl || "",
            team: prompt.team,
            title: prompt.title,
            promptText: prompt.text,
            tags: prompt.tags || [],
            customTagText: "",
            coverImageUrl: prompt.coverImageUrl || "",
            attachments: [],
          },
          prompt
        );
        if (providerModeFromResponse === "sharepoint" || dataProviderMode === "sharepoint") {
          upsertPromptInState(updatedPrompt);
        } else {
          updatePromptInStore(updatedPrompt);
        }

        const voterKey = currentUser.upn.trim().toLowerCase();
        const voters = Array.isArray(updatedPrompt.votersUpn)
          ? updatedPrompt.votersUpn
          : Array.isArray(updatedPrompt.votedByUpns)
            ? updatedPrompt.votedByUpns
            : [];
        const isNowVoted = !!voterKey && voters.some((upn) => upn.trim().toLowerCase() === voterKey);
        setStatusMessage(isNowVoted ? "Thanks for your vote." : "Vote removed.");
        setStatusIntent("success");
      } catch (error) {
        console.error("Prompt vote failed", {
          error,
          promptId: prompt.id,
          voterUpn: currentUser.upn,
        });
        if (dataProviderMode === "sharepoint") {
          setStatusMessage("Could not upvote this prompt.");
          setStatusIntent("error");
          return;
        }
        const updated = upvotePrompt(prompt.id, currentUser.upn);
        if (!updated) {
          setStatusMessage("Could not upvote this prompt.");
          setStatusIntent("error");
          return;
        }
        setStatusMessage("Thanks for your vote.");
        setStatusIntent("success");
      }
    })();
  }

  function toLocalPromptRecord(apiPrompt: PromptRecord, form: SubmitForm, existingPrompt?: PromptRecord): PromptRecord {
    const createdByUpn = (apiPrompt.createdByUpn || "").trim() || "unknown@unknown";
    const createdByName = (apiPrompt.createdByName || "").trim() || "Unknown";
    const author = resolvePromptAuthor(apiPrompt.author, createdByName, createdByUpn);

    return {
      ...apiPrompt,
      id: apiPrompt.id || uid(),
      title: apiPrompt.title || form.title.trim(),
      text: apiPrompt.text || apiPrompt.promptText || form.promptText.trim(),
      author,
      createdByUpn,
      createdByName,
      app: apiPrompt.app || form.app.trim(),
      agentId: toAgentValue(apiPrompt.agentId, form.agentId),
      agentName: toAgentValue(apiPrompt.agentName, form.agentName),
      agentUrl: toAgentValue(apiPrompt.agentUrl, form.agentUrl),
      team: apiPrompt.team || form.team.trim(),
      coverImageUrl:
        typeof apiPrompt.coverImageUrl === "string"
          ? apiPrompt.coverImageUrl || undefined
          : form.coverImageUrl || undefined,
      coverImageSelected:
        typeof apiPrompt.coverImageSelected === "boolean"
          ? apiPrompt.coverImageSelected
          : form.coverImageUrl.trim().length > 0 || (existingPrompt ? hasSelectedCoverImage(existingPrompt) : false),
      usage: typeof apiPrompt.usage === "number" ? apiPrompt.usage : 0,
      votes: typeof apiPrompt.votes === "number" ? apiPrompt.votes : 0,
      votersUpn: Array.isArray(apiPrompt.votersUpn)
        ? apiPrompt.votersUpn
        : Array.isArray(apiPrompt.votedByUpns)
          ? apiPrompt.votedByUpns
          : existingPrompt?.votersUpn || [],
      votedByUpns: Array.isArray(apiPrompt.votedByUpns) ? apiPrompt.votedByUpns : [],
      savedByUpns: Array.isArray(apiPrompt.savedByUpns) ? apiPrompt.savedByUpns : existingPrompt?.savedByUpns || [],
      isOfficial:
        typeof apiPrompt.isOfficial === "boolean"
          ? apiPrompt.isOfficial
          : existingPrompt?.isOfficial ?? false,
      tags: Array.isArray(apiPrompt.tags)
        ? normalizePromptTagInputs(apiPrompt.tags)
        : normalizePromptTagInputs(form.tags || []),
      attachments: Array.isArray(apiPrompt.attachments) ? apiPrompt.attachments : [],
      createdAt: apiPrompt.createdAt || new Date().toISOString(),
      updatedAt: apiPrompt.updatedAt || new Date().toISOString(),
    };
  }

  async function toggleOfficialStatus(prompt: PromptRecord, isOfficial: boolean) {
    if (!isAdmin) {
      setStatusMessage("Only admins can update official status.");
      setStatusIntent("error");
      return;
    }
    if (dataProviderMode === "sharepoint" && !isNumericPromptId(prompt.id)) {
      setStatusMessage("This prompt is not backed by SharePoint. Refresh or re-create it.");
      setStatusIntent("error");
      return;
    }

    setOfficialTogglePromptId(prompt.id);
    try {
      const response = await fetch(`/api/prompts/${encodeURIComponent(prompt.id)}/official`, {
        method: "PATCH",
        headers: {
          "Content-Type": "application/json",
          "x-user-upn": currentUser.upn,
          "x-user-name": currentUser.name,
        },
        body: JSON.stringify({ isOfficial }),
      });
      const providerModeFromResponse = normalizeProviderMode(response.headers.get("x-data-provider"));
      if (providerModeFromResponse !== "unknown") {
        setDataProviderMode(providerModeFromResponse);
      }

      const payload = (await response.json().catch(() => null)) as PromptRecord | ApiErrorPayload | null;
      if (!response.ok) {
        const responseError =
          payload && typeof payload === "object" && !Array.isArray(payload) && typeof payload.error === "string"
            ? payload.error
            : "";
        setStatusMessage(responseError || "Could not update official status.");
        setStatusIntent("error");
        return;
      }

      if (!payload || typeof payload !== "object" || Array.isArray(payload) || !("id" in payload)) {
        setStatusMessage("Could not update official status.");
        setStatusIntent("error");
        return;
      }

      const updatedPrompt = toLocalPromptRecord(
        payload as PromptRecord,
        {
          app: prompt.app,
          agentId: prompt.agentId || "",
          agentName: prompt.agentName || "",
          agentUrl: prompt.agentUrl || "",
          team: prompt.team,
          title: prompt.title,
          promptText: prompt.text,
          tags: prompt.tags || [],
          customTagText: "",
          coverImageUrl: prompt.coverImageUrl || "",
          attachments: [],
        },
        prompt
      );
      if (providerModeFromResponse === "sharepoint" || dataProviderMode === "sharepoint") {
        upsertPromptInState(updatedPrompt);
      } else {
        updatePromptInStore(updatedPrompt);
      }
      setStatusMessage(isOfficial ? "Prompt marked as Official." : "Official badge removed.");
      setStatusIntent("success");
    } catch {
      setStatusMessage("Could not update official status.");
      setStatusIntent("error");
    } finally {
      setOfficialTogglePromptId((current) => (current === prompt.id ? null : current));
    }
  }

  function toggleSave(prompt: PromptRecord) {
    if (dataProviderMode === "sharepoint") {
      const userUpn = currentUser.upn.trim();
      const userUpnKey = normalize(userUpn);
      if (!userUpnKey) {
        setStatusMessage("Could not update bookmark right now.");
        setStatusIntent("error");
        return;
      }

      const bookmarkedIds = readSharePointBookmarkedPromptIds(userUpn);
      const isCurrentlySaved = bookmarkedIds.has(prompt.id);
      if (isCurrentlySaved) {
        bookmarkedIds.delete(prompt.id);
      } else {
        bookmarkedIds.add(prompt.id);
      }
      writeSharePointBookmarkedPromptIds(userUpn, bookmarkedIds);

      setPrompts((current) =>
        current.map((item) =>
          item.id === prompt.id
            ? mergeSavedStateForUser(item, userUpn, !isCurrentlySaved)
            : item
        )
      );
      setStatusMessage(!isCurrentlySaved ? "Prompt bookmarked." : "Bookmark removed.");
      setStatusIntent("success");
      return;
    }

    const updated = toggleSavePrompt(prompt.id, currentUser.upn);
    if (!updated) {
      setStatusMessage("Could not update bookmark right now.");
      setStatusIntent("error");
      return;
    }

    const currentUpn = currentUser.upn.trim().toLowerCase();
    const isNowSaved = Array.isArray(updated.savedByUpns)
      && updated.savedByUpns.some((upn) => upn.trim().toLowerCase() === currentUpn);

    setStatusMessage(isNowSaved ? "Prompt bookmarked." : "Bookmark removed.");
    setStatusIntent("success");
  }

  async function uploadPendingAttachments(promptId: string, files: File[]) {
    let uploadedCount = 0;
    let failedCount = 0;

    for (let index = 0; index < files.length; index += 1) {
      const file = files[index];
      const formData = new FormData();
      formData.append("file", file);
      formData.append("uploadedByUpn", currentUser.upn);
      formData.append("uploadedByName", currentUser.name);
      setStatusMessage(`Uploading attachment ${index + 1}/${files.length}...`);
      setStatusIntent("success");

      try {
        const uploadResponse = await fetch(`/api/prompts/${encodeURIComponent(promptId)}/attachments`, {
          method: "POST",
          body: formData,
        });

        if (uploadResponse.ok) {
          uploadedCount += 1;
        } else {
          const payload = (await uploadResponse.json().catch(() => null)) as ApiErrorPayload | null;
          const message = payload && typeof payload.error === "string" ? payload.error : "Attachment upload failed.";
          console.warn("[prompts] attachment upload failed", {
            promptId,
            fileName: file.name,
            status: uploadResponse.status,
            message,
          });
          failedCount += 1;
        }
      } catch {
        console.warn("[prompts] attachment upload request failed", { promptId, fileName: file.name });
        failedCount += 1;
      }
    }

    return { uploadedCount, failedCount };
  }

  function closeSubmitDialog() {
    setShowSubmit(false);
    setSubmitMode("create");
    setEditingPromptId(null);
    setSubmitForm(EMPTY_SUBMIT_FORM);
  }

  function openCreatePromptDialog() {
    setSubmitMode("create");
    setEditingPromptId(null);
    setSubmitForm(EMPTY_SUBMIT_FORM);
    setShowSubmit(true);
  }

  function openEditPromptDialog(prompt: PromptRecord) {
    if (!isPromptOwner(prompt, currentUser.upn)) {
      setStatusMessage("Only the prompt owner can edit this prompt.");
      setStatusIntent("error");
      return;
    }
    if (dataProviderMode === "sharepoint" && !isNumericPromptId(prompt.id)) {
      setStatusMessage("This prompt is not backed by SharePoint. Refresh or re-create it.");
      setStatusIntent("error");
      return;
    }

    setSubmitMode("edit");
    setEditingPromptId(prompt.id);
    setSubmitForm({
      app: prompt.app || "",
      agentId: prompt.agentId || "",
      agentName: prompt.agentName || "",
      agentUrl: prompt.agentUrl || "",
      team: prompt.team || "",
      title: prompt.title || "",
      promptText: prompt.text || "",
      tags: normalizePromptTagInputs(prompt.tags || []),
      customTagText: "",
      coverImageUrl: prompt.coverImageUrl || "",
      attachments: [],
    });
    setShowSubmit(true);
  }

  async function onDeletePrompt(prompt: PromptRecord) {
    if (!isPromptOwner(prompt, currentUser.upn)) {
      setStatusMessage("Only the prompt owner can delete this prompt.");
      setStatusIntent("error");
      return;
    }
    if (dataProviderMode === "sharepoint" && !isNumericPromptId(prompt.id)) {
      setStatusMessage("This prompt is not backed by SharePoint. Refresh or re-create it.");
      setStatusIntent("error");
      return;
    }

    if (!window.confirm("Delete prompt?")) {
      return;
    }

    try {
      const response = await fetch(`/api/prompts/${encodeURIComponent(prompt.id)}`, {
        method: "DELETE",
      });

      if (!response.ok) {
        const payload = (await response.json().catch(() => null)) as ApiErrorPayload | null;
        const responseError = payload && typeof payload.error === "string" ? payload.error : "";
        if (response.status === 404) {
          if (dataProviderMode !== "sharepoint") {
            deletePromptFromStore(prompt.id);
          }
          removePromptFromState(prompt.id);
          setSelectedPrompt((current) => (current?.id === prompt.id ? null : current));
          if (editingPromptId === prompt.id) {
            closeSubmitDialog();
          }
          setStatusMessage("Prompt deleted.");
          setStatusIntent("success");
          return;
        }
        setStatusMessage(responseError || "Could not delete this prompt right now.");
        setStatusIntent("error");
        return;
      }

      if (dataProviderMode === "sharepoint") {
        removePromptFromState(prompt.id);
      } else {
        deletePromptFromStore(prompt.id);
      }
      setSelectedPrompt((current) => (current?.id === prompt.id ? null : current));
      if (editingPromptId === prompt.id) {
        closeSubmitDialog();
      }
      setStatusMessage("Prompt deleted.");
      setStatusIntent("success");
    } catch {
      setStatusMessage("Could not delete this prompt right now.");
      setStatusIntent("error");
    }
  }

  async function submitPrompt() {
    const form = submitForm;
    const sanitizedCoverImageUrl = form.coverImageUrl;
    const pendingAttachments = form.attachments;
    const normalizedTags = normalizePromptTagInputs(form.tags || []);
    if (!form.app.trim() || !form.team.trim() || !form.title.trim() || !form.promptText.trim()) {
      setStatusMessage("Please fill all required fields.");
      setStatusIntent("error");
      return;
    }
    if (normalizedTags.length === 0) {
      setStatusMessage("Select at least 1 tag.");
      setStatusIntent("error");
      return;
    }

    const isEditMode = submitMode === "edit" && !!editingPromptId;
    if (submitMode === "edit" && !editingPromptId) {
      setStatusMessage("Could not find the prompt to edit.");
      setStatusIntent("error");
      return;
    }

    if (isEditMode) {
      const current = prompts.find((prompt) => prompt.id === editingPromptId);
      if (!current || !isPromptOwner(current, currentUser.upn)) {
        setStatusMessage("Only the prompt owner can edit this prompt.");
        setStatusIntent("error");
        return;
      }
    }

    const existingPrompt = isEditMode
      ? prompts.find((prompt) => prompt.id === editingPromptId)
      : undefined;
    const createdByUpn = (existingPrompt?.createdByUpn || currentUser.upn || "").trim();
    const createdByName = (existingPrompt?.createdByName || currentUser.name || currentUser.upn || "").trim();

    try {
      const editPromptId = editingPromptId || "";
      const coverImageIncluded = !!sanitizedCoverImageUrl;
      const requestBody = {
        title: form.title.trim(),
        promptText: form.promptText.trim(),
        app: form.app.trim(),
        agentId: form.agentId.trim(),
        agentName: form.agentName.trim(),
        agentUrl: form.agentUrl.trim(),
        team: form.team.trim(),
        tags: normalizedTags,
        createdByUpn,
        createdByName,
        coverImageIncluded,
        ...(isEditMode
          ? { coverImageUrl: sanitizedCoverImageUrl || "" }
          : sanitizedCoverImageUrl
            ? { coverImageUrl: sanitizedCoverImageUrl }
            : {}),
      };
      const response = await fetch(
        isEditMode ? `/api/prompts/${encodeURIComponent(editPromptId)}` : "/api/prompts",
        {
          method: isEditMode ? "PUT" : "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(requestBody),
        }
      );
      const providerModeFromResponse = normalizeProviderMode(response.headers.get("x-data-provider"));
      if (providerModeFromResponse !== "unknown") {
        setDataProviderMode(providerModeFromResponse);
      }

      const payload = (await response.json().catch(() => null)) as
        | ApiErrorPayload
        | PromptRecord
        | null;

      if (!response.ok) {
        const responseError =
          payload && typeof payload === "object" && !Array.isArray(payload) && typeof payload.error === "string"
            ? payload.error
            : "";
        const normalizedResponseError = responseError.trim().toLowerCase();

        if (isEditMode && response.status === 404 && existingPrompt) {
          const locallyUpdated: PromptRecord = {
            ...existingPrompt,
            title: form.title.trim(),
            text: form.promptText.trim(),
            promptText: form.promptText.trim(),
            app: form.app.trim(),
            agentId: form.agentId.trim() || undefined,
            agentName: form.agentName.trim() || undefined,
            agentUrl: form.agentUrl.trim() || undefined,
            team: form.team.trim(),
            tags: normalizedTags,
            coverImageUrl: form.coverImageUrl || undefined,
            coverImageSelected: !!form.coverImageUrl.trim(),
            updatedAt: new Date().toISOString(),
          };
          if (dataProviderMode === "sharepoint") {
            upsertPromptInState(locallyUpdated);
          } else {
            updatePromptInStore(locallyUpdated);
          }
          closeSubmitDialog();
          setStatusMessage("Prompt updated.");
          setStatusIntent("success");
          return;
        }

        if (
          response.status === 413
          || normalizedResponseError.includes("cover image too large")
          || normalizedResponseError.includes("compressed under 1.5mb")
        ) {
          setStatusMessage(
            responseError || "Cover image too large (max 1.5MB). Please choose a smaller image."
          );
        } else if (
          providerModeFromResponse === "sharepoint"
          || isSharePointFailure(responseError)
        ) {
          console.error("Prompt submit failed", {
            status: response.status,
            providerMode: providerModeFromResponse,
            error: responseError,
            payload,
            requestBody: {
              title: requestBody.title,
              app: requestBody.app,
              team: requestBody.team,
              tags: requestBody.tags,
              promptTextLength: requestBody.promptText.length,
              coverImageIncluded: typeof requestBody.coverImageUrl === "string" && !!requestBody.coverImageUrl,
              attachmentCount: pendingAttachments.length,
            },
          });
          setStatusMessage(SHAREPOINT_WRITE_ERROR_MESSAGE);
        } else if (responseError === "Validation failed") {
          setStatusMessage("Please choose app/department, add title/prompt text, and select at least one tag.");
        } else if (responseError) {
          setStatusMessage(responseError);
        } else {
          setStatusMessage(
            isEditMode ? "Could not update prompt right now. Please try again." : "Could not submit prompt right now. Please try again."
          );
        }
        setStatusIntent("error");
        return;
      }

      if (!payload || typeof payload !== "object" || Array.isArray(payload)) {
        setStatusMessage(
          isEditMode ? "Could not update prompt right now. Please try again." : "Could not submit prompt right now. Please try again."
        );
        setStatusIntent("error");
        return;
      }

      const saved = payload as PromptRecord;
      const savedId = saved.id || editPromptId || uid();
      const existingPrompt = isEditMode
        ? prompts.find((prompt) => prompt.id === savedId || prompt.id === editPromptId)
        : undefined;
      const shouldIgnoreAttachments = false;
      const { uploadedCount, failedCount } =
        savedId && pendingAttachments.length > 0 && !shouldIgnoreAttachments
          ? await uploadPendingAttachments(savedId, pendingAttachments)
          : { uploadedCount: 0, failedCount: 0 };

      const nextPrompt = toLocalPromptRecord(
        {
          ...saved,
          id: savedId,
          tags: Array.isArray(saved.tags) ? saved.tags : normalizedTags,
        },
        shouldIgnoreAttachments
          ? { ...form, coverImageUrl: "", attachments: [] }
          : { ...form, coverImageUrl: sanitizedCoverImageUrl, attachments: pendingAttachments },
        existingPrompt
      );

      if (isEditMode) {
        if (dataProviderMode === "sharepoint") {
          upsertPromptInState(nextPrompt);
        } else {
          updatePromptInStore(nextPrompt);
        }
      } else {
        if (dataProviderMode === "sharepoint") {
          upsertPromptInState(nextPrompt);
        } else {
          addPrompt(nextPrompt);
        }
      }

      closeSubmitDialog();
      if (!isEditMode) {
        setSortBy("recent");
      }

      const actionLabel = isEditMode ? "Prompt updated." : "Prompt submitted.";
      if (pendingAttachments.length > 0 && failedCount > 0) {
        setStatusMessage(
          `${actionLabel} Uploaded ${uploadedCount}/${pendingAttachments.length} attachments.`
        );
        setStatusIntent("error");
      } else if (uploadedCount > 0) {
        setStatusMessage(`${actionLabel} Uploaded ${uploadedCount} attachment${uploadedCount === 1 ? "" : "s"}.`);
        setStatusIntent("success");
      } else {
        setStatusMessage(actionLabel);
        setStatusIntent("success");
      }
    } catch (error: unknown) {
      const message = error instanceof Error ? error.message.toLowerCase() : "";
      console.error("Prompt submit failed", {
        error,
        providerMode: dataProviderMode,
        submitMode,
        promptId: editingPromptId,
      });
      if (
        message.includes("cover image too large")
        || message.includes("compressed under 1.5mb")
        || message.includes("quota")
        || message.includes("storage")
      ) {
        setStatusMessage("Cover image too large (max 1.5MB). Please choose a smaller image.");
      } else if (dataProviderMode === "sharepoint" || isSharePointFailure(message)) {
        setStatusMessage(SHAREPOINT_WRITE_ERROR_MESSAGE);
      } else {
        setStatusMessage(
          submitMode === "edit" ? "Could not update prompt right now. Please try again." : "Could not submit prompt right now. Please try again."
        );
      }
      setStatusIntent("error");
    }
  }

  return (
    <div className="prompt-library-root">
      <div className="prompt-library-header">
        <Title1>Prompt Library</Title1>
        <Body1>A searchable repository of prompts. Filter by app, team, and relevance.</Body1>
      </div>

      <PromptToolbar
        query={query}
        appFilter={appFilter}
        agentFilter={agentFilter}
        teamFilter={teamFilter}
        officialFilter={officialFilter}
        sortBy={sortBy}
        apps={apps}
        agents={agentFilterOptions}
        teams={teams}
        onQueryChange={setQuery}
        onAppChange={setAppFilter}
        onAgentChange={setAgentFilter}
        onTeamChange={setTeamFilter}
        onOfficialFilterChange={setOfficialFilter}
        onSortChange={setSortBy}
        onClear={clearFilters}
        onSubmitOpen={openCreatePromptDialog}
      />

      <div className="prompt-results-meta" role="status" aria-live="polite">
        {filtered.length} result{filtered.length === 1 ? "" : "s"}
      </div>

      <div className="prompt-library-list">
        {filtered.length === 0 && <PromptEmptyState onClear={clearFilters} />}
        {filtered.map((prompt) => (
          <PromptCard
            key={prompt.id}
            prompt={prompt}
            currentUserUpn={currentUser.upn}
            defaultPromptImageUrl={appSettings.defaultPromptImageUrl}
            appIcons={appSettings.appIcons}
            onCopy={copyPrompt}
            onShare={sharePrompt}
            onDetails={(item) => setSelectedPrompt(item)}
            onUpvote={upvote}
            onToggleSave={toggleSave}
            onEdit={openEditPromptDialog}
            onDelete={onDeletePrompt}
          />
        ))}
      </div>

      <PromptDetailsDialog
        open={!!selectedPrompt}
        prompt={selectedPrompt}
        dataProviderMode={dataProviderMode}
        defaultPromptImageUrl={appSettings.defaultPromptImageUrl}
        appIcons={appSettings.appIcons}
        onOpenChange={(open) => {
          if (!open) setSelectedPrompt(null);
        }}
        onCopy={copyPrompt}
        onShare={sharePrompt}
        onToggleSave={toggleSave}
        isAdmin={isAdmin}
        isOfficialToggleLoading={officialTogglePromptId === selectedPrompt?.id}
        onToggleOfficial={toggleOfficialStatus}
        onEdit={openEditPromptDialog}
        onDelete={onDeletePrompt}
      />

      <PromptSubmitDialog
        open={showSubmit}
        mode={submitMode}
        values={submitForm}
        suggestedTags={suggestedTags}
        appOptions={appSettings.apps}
        agentOptions={agents}
        departmentOptions={appSettings.departments}
        mediaUploadEnabled={true}
        onOpenChange={(open) => {
          if (!open) {
            closeSubmitDialog();
            return;
          }
          setShowSubmit(true);
        }}
        onChange={setSubmitForm}
        onValidationMessage={(message) => {
          setStatusMessage(message);
          setStatusIntent("error");
        }}
        onSubmit={submitPrompt}
      />

      {statusMessage && (
        <div className="prompt-status" role="status" aria-live="polite">
          <MessageBar intent={statusIntent}>
            <MessageBarBody>{statusMessage}</MessageBarBody>
          </MessageBar>
        </div>
      )}
    </div>
  );
}
