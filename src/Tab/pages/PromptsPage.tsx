import * as React from "react";
import {
  Body1,
  MessageBar,
  MessageBarBody,
  Title1,
} from "@fluentui/react-components";
import * as microsoftTeams from "@microsoft/teams-js";
import { PromptPreferences, PromptRecord, PromptSort } from "../models/prompt";
import { APP_CATALOG, normalizeAppKey } from "../data/appCatalog";
import { PROMPTS_SEED } from "../data/promptsSeed";
import {
  addPrompt,
  getAllPrompts,
  updatePromptUsage,
  upvotePrompt,
  seedPromptsIfEmpty,
  subscribePrompts,
} from "../data/promptsStore";
import { useCurrentUser } from "../hooks/useCurrentUser";
import PromptToolbar from "./prompts/PromptToolbar";
import PromptCard from "./prompts/PromptCard";
import PromptDetailsDialog from "./prompts/PromptDetailsDialog";
import PromptSubmitDialog from "./prompts/PromptSubmitDialog";
import PromptEmptyState from "./prompts/PromptEmptyState";

const PREFERENCES_KEY = "adoptionArcade.prompts.filters.v1";
const ALL_APP_FILTER = "all";

type SubmitForm = {
  app: string;
  team: string;
  title: string;
  promptText: string;
  coverImageUrl: string;
  attachments: File[];
};

const DEFAULT_PREFS: PromptPreferences = {
  query: "",
  appFilter: ALL_APP_FILTER,
  teamFilter: "All",
  sortBy: "popular",
};

const EMPTY_SUBMIT_FORM: SubmitForm = {
  app: "",
  team: "",
  title: "",
  promptText: "",
  coverImageUrl: "",
  attachments: [],
};

function normalize(value: string): string {
  return value.trim().toLowerCase();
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

function loadPreferences(): PromptPreferences {
  try {
    const raw = localStorage.getItem(PREFERENCES_KEY);
    if (!raw) return DEFAULT_PREFS;
    const parsed = JSON.parse(raw) as Partial<PromptPreferences>;
    const sortBy: PromptSort =
      parsed.sortBy === "recent" || parsed.sortBy === "top" ? parsed.sortBy : "popular";
    const rawAppFilter = typeof parsed.appFilter === "string" ? parsed.appFilter : ALL_APP_FILTER;
    const appFilter =
      rawAppFilter === "All" || rawAppFilter === ALL_APP_FILTER
        ? ALL_APP_FILTER
        : normalizeAppKey(rawAppFilter);

    return {
      query: typeof parsed.query === "string" ? parsed.query : "",
      appFilter,
      teamFilter: typeof parsed.teamFilter === "string" ? parsed.teamFilter : "All",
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

function isUserCanceledShare(error: unknown): boolean {
  if (!error || typeof error !== "object") return false;

  const maybeError = error as { errorCode?: number; message?: string };
  if (maybeError.errorCode === microsoftTeams.ErrorCode.USER_ABORT) {
    return true;
  }

  const message = (maybeError.message || "").toLowerCase();
  return message.includes("abort") || message.includes("cancel");
}

export default function PromptsPage() {
  const preferences = React.useMemo(loadPreferences, []);
  const currentUser = useCurrentUser();

  const [query, setQuery] = React.useState(preferences.query);
  const [debouncedQuery, setDebouncedQuery] = React.useState(preferences.query);
  const [appFilter, setAppFilter] = React.useState(preferences.appFilter);
  const [teamFilter, setTeamFilter] = React.useState(preferences.teamFilter);
  const [sortBy, setSortBy] = React.useState<PromptSort>(preferences.sortBy);

  const [prompts, setPrompts] = React.useState<PromptRecord[]>([]);
  const [selectedPrompt, setSelectedPrompt] = React.useState<PromptRecord | null>(null);
  const [statusMessage, setStatusMessage] = React.useState<string | null>(null);
  const [statusIntent, setStatusIntent] = React.useState<"success" | "error">("success");
  const [showSubmit, setShowSubmit] = React.useState(false);
  const [submitForm, setSubmitForm] = React.useState<SubmitForm>(EMPTY_SUBMIT_FORM);

  React.useEffect(() => {
    seedPromptsIfEmpty(PROMPTS_SEED);
    setPrompts(getAllPrompts());
    return subscribePrompts(() => setPrompts(getAllPrompts()));
  }, []);

  React.useEffect(() => {
    const timeoutId = window.setTimeout(() => setDebouncedQuery(query), 200);
    return () => window.clearTimeout(timeoutId);
  }, [query]);

  React.useEffect(() => {
    const next: PromptPreferences = { query, appFilter, teamFilter, sortBy };
    localStorage.setItem(PREFERENCES_KEY, JSON.stringify(next));
  }, [query, appFilter, teamFilter, sortBy]);

  React.useEffect(() => {
    if (!statusMessage) return;
    const timeoutId = window.setTimeout(() => setStatusMessage(null), 2600);
    return () => window.clearTimeout(timeoutId);
  }, [statusMessage]);

  const apps = React.useMemo(
    () => {
      const keys = Array.from(new Set(prompts.map((prompt) => normalizeAppKey(prompt.app))));
      const sorted = keys.sort((a, b) => APP_CATALOG[a].label.localeCompare(APP_CATALOG[b].label));
      return [
        { value: ALL_APP_FILTER, label: "All apps" },
        ...sorted.map((key) => ({
          value: key,
          label: APP_CATALOG[key].label,
        })),
      ];
    },
    [prompts]
  );
  const teams = React.useMemo(
    () => ["All", ...Array.from(new Set(prompts.map((prompt) => prompt.team))).sort()],
    [prompts]
  );

  const filtered = React.useMemo(() => {
    const q = normalize(debouncedQuery);
    let items = prompts.slice();

    if (appFilter !== ALL_APP_FILTER) {
      items = items.filter((item) => normalizeAppKey(item.app) === appFilter);
    }

    if (teamFilter !== "All") {
      items = items.filter((item) => item.team === teamFilter);
    }

    if (q) {
      items = items.filter((item) =>
        normalize([item.title, item.text, item.tags.join(" "), item.app, item.team, item.author].join(" ")).includes(q)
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
  }, [prompts, appFilter, teamFilter, debouncedQuery, sortBy]);

  function clearFilters() {
    setQuery("");
    setAppFilter(ALL_APP_FILTER);
    setTeamFilter("All");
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
    const copied = await copyToClipboard(prompt.text);
    if (copied) {
      updatePromptUsage(prompt.id, 1);
    }
    setStatusMessage(copied ? "Copied prompt to clipboard." : "Clipboard is unavailable in this context.");
    setStatusIntent(copied ? "success" : "error");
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
    const updated = upvotePrompt(prompt.id, currentUser.upn);
    if (!updated) {
      setStatusMessage("Could not upvote this prompt.");
      setStatusIntent("error");
      return;
    }
    const voterKey = currentUser.upn.trim().toLowerCase();
    const voters = Array.isArray(updated.votersUpn)
      ? updated.votersUpn
      : Array.isArray(updated.votedByUpns)
        ? updated.votedByUpns
        : [];
    const isNowVoted = !!voterKey && voters.some((upn) => upn.trim().toLowerCase() === voterKey);
    setStatusMessage(isNowVoted ? "Thanks for your vote." : "Vote removed.");
    setStatusIntent("success");
  }

  async function submitPrompt() {
    const form = submitForm;
    if (!form.app.trim() || !form.team.trim() || !form.title.trim() || !form.promptText.trim()) {
      setStatusMessage("Please fill all required fields.");
      setStatusIntent("error");
      return;
    }

    try {
      const response = await fetch("/api/prompts", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          title: form.title.trim(),
          promptText: form.promptText.trim(),
          createdByUpn: currentUser.upn,
          createdByName: currentUser.name,
          app: form.app.trim(),
          team: form.team.trim(),
          ...(form.coverImageUrl ? { coverImageUrl: form.coverImageUrl } : {}),
        }),
      });

      const payload = (await response.json().catch(() => null)) as
        | ApiErrorPayload
        | PromptRecord
        | null;

      if (!response.ok) {
        const responseError =
          payload && typeof payload === "object" && !Array.isArray(payload) && typeof payload.error === "string"
            ? payload.error
            : "";

        if (response.status === 413) {
          setStatusMessage("The selected cover image is too large. Please choose a smaller image.");
        } else if (responseError === "Validation failed") {
          setStatusMessage("Please choose app/department and add title/prompt text, then try again.");
        } else {
          setStatusMessage("Could not submit prompt right now. Please try again.");
        }
        setStatusIntent("error");
        return;
      }

      if (!payload || typeof payload !== "object" || Array.isArray(payload)) {
        setStatusMessage("Could not submit prompt right now. Please try again.");
        setStatusIntent("error");
        return;
      }

      const created = payload as PromptRecord;
      const createdByUpn = (created.createdByUpn || "").trim();
      const createdByName = (created.createdByName || "").trim();
      const author = resolvePromptAuthor(created.author, createdByName, createdByUpn);
      let uploadedAttachmentsCount = 0;
      let failedAttachmentsCount = 0;

      if (created.id && form.attachments.length > 0) {
        for (const file of form.attachments) {
          const formData = new FormData();
          formData.append("file", file);
          formData.append("uploadedByUpn", currentUser.upn);
          formData.append("uploadedByName", currentUser.name);

          try {
            const uploadResponse = await fetch(`/api/prompts/${encodeURIComponent(created.id)}/attachments`, {
              method: "POST",
              body: formData,
            });

            if (uploadResponse.ok) {
              uploadedAttachmentsCount += 1;
            } else {
              failedAttachmentsCount += 1;
            }
          } catch {
            failedAttachmentsCount += 1;
          }
        }
      }

      addPrompt({
        ...created,
        id: created.id || uid(),
        title: created.title,
        text: created.text || form.promptText.trim(),
        author,
        createdByUpn,
        createdByName,
        app: created.app || form.app.trim(),
        team: created.team || form.team.trim(),
        coverImageUrl: created.coverImageUrl || form.coverImageUrl || undefined,
        usage: typeof created.usage === "number" ? created.usage : 0,
        votes: typeof created.votes === "number" ? created.votes : 0,
        votersUpn: Array.isArray(created.votersUpn)
          ? created.votersUpn
          : Array.isArray(created.votedByUpns)
            ? created.votedByUpns
            : [],
        votedByUpns: Array.isArray(created.votedByUpns) ? created.votedByUpns : [],
        tags: Array.isArray(created.tags) ? created.tags : [],
        attachments: Array.isArray(created.attachments) ? created.attachments : [],
        createdAt: created.createdAt || new Date().toISOString(),
        updatedAt: created.updatedAt || new Date().toISOString(),
      });
      setSubmitForm(EMPTY_SUBMIT_FORM);
      setShowSubmit(false);
      setSortBy("recent");
      if (form.attachments.length > 0 && failedAttachmentsCount > 0) {
        setStatusMessage(
          `Prompt submitted. Uploaded ${uploadedAttachmentsCount}/${form.attachments.length} attachments.`
        );
        setStatusIntent("error");
      } else if (uploadedAttachmentsCount > 0) {
        setStatusMessage(`Prompt submitted with ${uploadedAttachmentsCount} attachment${uploadedAttachmentsCount === 1 ? "" : "s"}.`);
        setStatusIntent("success");
      } else {
        setStatusMessage("Prompt submitted.");
        setStatusIntent("success");
      }
    } catch (error: unknown) {
      const message = error instanceof Error ? error.message.toLowerCase() : "";
      if (message.includes("quota") || message.includes("storage")) {
        setStatusMessage("Cover image is too large for local storage. Please choose a smaller image.");
      } else {
        setStatusMessage("Could not submit prompt right now. Please try again.");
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
        teamFilter={teamFilter}
        sortBy={sortBy}
        apps={apps}
        teams={teams}
        onQueryChange={setQuery}
        onAppChange={setAppFilter}
        onTeamChange={setTeamFilter}
        onSortChange={setSortBy}
        onClear={clearFilters}
        onSubmitOpen={() => {
          setSubmitForm(EMPTY_SUBMIT_FORM);
          setShowSubmit(true);
        }}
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
            onCopy={copyPrompt}
            onShare={sharePrompt}
            onDetails={(item) => setSelectedPrompt(item)}
            onUpvote={upvote}
          />
        ))}
      </div>

      <PromptDetailsDialog
        open={!!selectedPrompt}
        prompt={selectedPrompt}
        onOpenChange={(open) => {
          if (!open) setSelectedPrompt(null);
        }}
        onCopy={copyPrompt}
        onShare={sharePrompt}
      />

      <PromptSubmitDialog
        open={showSubmit}
        values={submitForm}
        onOpenChange={(open) => {
          setShowSubmit(open);
          if (!open) setSubmitForm(EMPTY_SUBMIT_FORM);
        }}
        onChange={setSubmitForm}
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
