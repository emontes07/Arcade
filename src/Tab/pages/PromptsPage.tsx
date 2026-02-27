import * as React from "react";
import { Body1, MessageBar, MessageBarBody, Title1 } from "@fluentui/react-components";
import { PromptPreferences, PromptRecord, PromptSort } from "../models/prompt";
import { PROMPTS_SEED } from "../data/promptsSeed";
import {
  addPrompt,
  getAllPrompts,
  seedPromptsIfEmpty,
  subscribePrompts,
  updatePromptUsage,
} from "../data/promptsStore";
import { useCurrentUser } from "../hooks/useCurrentUser";
import PromptToolbar from "./prompts/PromptToolbar";
import PromptCard from "./prompts/PromptCard";
import PromptDetailsDialog from "./prompts/PromptDetailsDialog";
import PromptSubmitDialog from "./prompts/PromptSubmitDialog";
import PromptEmptyState from "./prompts/PromptEmptyState";

const PREFERENCES_KEY = "adoptionArcade.prompts.filters.v1";

type SubmitForm = {
  title: string;
  promptText: string;
};

const DEFAULT_PREFS: PromptPreferences = {
  query: "",
  appFilter: "All",
  teamFilter: "All",
  sortBy: "popular",
};

const EMPTY_SUBMIT_FORM: SubmitForm = {
  title: "",
  promptText: "",
};

function normalize(value: string): string {
  return value.trim().toLowerCase();
}

function loadPreferences(): PromptPreferences {
  try {
    const raw = localStorage.getItem(PREFERENCES_KEY);
    if (!raw) return DEFAULT_PREFS;
    const parsed = JSON.parse(raw) as Partial<PromptPreferences>;
    const sortBy: PromptSort = parsed.sortBy === "recent" ? "recent" : "popular";
    return {
      query: typeof parsed.query === "string" ? parsed.query : "",
      appFilter: typeof parsed.appFilter === "string" ? parsed.appFilter : "All",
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
  const [runnerResult, setRunnerResult] = React.useState("Run a prompt to see a simulated response.");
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
    () => ["All", ...Array.from(new Set(prompts.map((prompt) => prompt.app))).sort()],
    [prompts]
  );
  const teams = React.useMemo(
    () => ["All", ...Array.from(new Set(prompts.map((prompt) => prompt.team))).sort()],
    [prompts]
  );

  const filtered = React.useMemo(() => {
    const q = normalize(debouncedQuery);
    let items = prompts.slice();

    if (appFilter !== "All") {
      items = items.filter((item) => item.app === appFilter);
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

    items.sort((a, b) => b.usage - a.usage || b.updatedAt.localeCompare(a.updatedAt));
    return items;
  }, [prompts, appFilter, teamFilter, debouncedQuery, sortBy]);

  function clearFilters() {
    setQuery("");
    setAppFilter("All");
    setTeamFilter("All");
    setSortBy("popular");
  }

  function copyPrompt(prompt: PromptRecord) {
    if (navigator.clipboard) {
      navigator.clipboard.writeText(prompt.text);
      setStatusMessage("Copied prompt to clipboard.");
      setStatusIntent("success");
      return;
    }
    setStatusMessage("Clipboard is unavailable in this context.");
    setStatusIntent("error");
  }

  function runPrompt(prompt: PromptRecord) {
    updatePromptUsage(prompt.id, 1);
    setRunnerResult(`Simulated result for: ${prompt.title}`);
    setStatusMessage("Ran prompt (simulated).");
    setStatusIntent("success");
  }

  async function submitPrompt() {
    const form = submitForm;
    if (!form.title.trim() || !form.promptText.trim()) {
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
        }),
      });

      const payload = (await response.json()) as ApiErrorPayload | PromptRecord;

      if (!response.ok) {
        if ((payload as ApiErrorPayload).error === "Validation failed") {
          setStatusMessage("Please add a title and prompt text, then try again.");
        } else {
          setStatusMessage("Could not submit prompt right now. Please try again.");
        }
        setStatusIntent("error");
        return;
      }

      const created = payload as PromptRecord;
      addPrompt({
        ...created,
        id: created.id || uid(),
        title: created.title,
        text: created.text || form.promptText.trim(),
        author: created.author || currentUser.name,
        app: created.app || "General",
        team: created.team || "General",
        usage: typeof created.usage === "number" ? created.usage : 0,
        tags: Array.isArray(created.tags) ? created.tags : [],
        createdAt: created.createdAt || new Date().toISOString(),
        updatedAt: created.updatedAt || new Date().toISOString(),
      });
      setSubmitForm(EMPTY_SUBMIT_FORM);
      setShowSubmit(false);
      setSortBy("recent");
      setStatusMessage("Prompt submitted.");
      setStatusIntent("success");
    } catch {
      setStatusMessage("Could not submit prompt right now. Please try again.");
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
        onSubmitOpen={() => setShowSubmit(true)}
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
            onCopy={copyPrompt}
            onRun={runPrompt}
            onDetails={(item) => setSelectedPrompt(item)}
          />
        ))}
      </div>

      <PromptDetailsDialog
        open={!!selectedPrompt}
        prompt={selectedPrompt}
        resultMessage={runnerResult}
        onOpenChange={(open) => {
          if (!open) setSelectedPrompt(null);
        }}
        onCopy={copyPrompt}
        onRun={runPrompt}
      />

      <PromptSubmitDialog
        open={showSubmit}
        values={submitForm}
        onOpenChange={setShowSubmit}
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
