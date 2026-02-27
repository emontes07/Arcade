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
import PromptToolbar from "./prompts/PromptToolbar";
import PromptCard from "./prompts/PromptCard";
import PromptDetailsDialog from "./prompts/PromptDetailsDialog";
import PromptSubmitDialog from "./prompts/PromptSubmitDialog";
import PromptEmptyState from "./prompts/PromptEmptyState";

const PREFERENCES_KEY = "adoptionArcade.prompts.filters.v1";

type SubmitForm = {
  title: string;
  app: string;
  team: string;
  text: string;
  author: string;
  tags: string;
  examples: string;
};

const DEFAULT_PREFS: PromptPreferences = {
  query: "",
  appFilter: "All",
  teamFilter: "All",
  sortBy: "popular",
};

const EMPTY_SUBMIT_FORM: SubmitForm = {
  title: "",
  app: "",
  team: "",
  text: "",
  author: "",
  tags: "",
  examples: "",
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

export default function PromptsPage() {
  const preferences = React.useMemo(loadPreferences, []);

  const [query, setQuery] = React.useState(preferences.query);
  const [debouncedQuery, setDebouncedQuery] = React.useState(preferences.query);
  const [appFilter, setAppFilter] = React.useState(preferences.appFilter);
  const [teamFilter, setTeamFilter] = React.useState(preferences.teamFilter);
  const [sortBy, setSortBy] = React.useState<PromptSort>(preferences.sortBy);

  const [prompts, setPrompts] = React.useState<PromptRecord[]>([]);
  const [selectedPrompt, setSelectedPrompt] = React.useState<PromptRecord | null>(null);
  const [statusMessage, setStatusMessage] = React.useState<string | null>(null);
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
      return;
    }
    setStatusMessage("Clipboard is unavailable in this context.");
  }

  function runPrompt(prompt: PromptRecord) {
    updatePromptUsage(prompt.id, 1);
    setRunnerResult(`Simulated result for: ${prompt.title}`);
    setStatusMessage("Ran prompt (simulated).");
  }

  function submitPrompt() {
    const form = submitForm;
    if (!form.title || !form.app || !form.team || !form.text || !form.author) {
      setStatusMessage("Please fill all required fields.");
      return;
    }

    const now = new Date().toISOString();
    const record: PromptRecord = {
      id: uid(),
      title: form.title.trim(),
      app: form.app.trim(),
      team: form.team.trim(),
      text: form.text.trim(),
      author: form.author.trim(),
      usage: 0,
      tags: form.tags
        .split(",")
        .map((tag) => tag.trim())
        .filter(Boolean),
      examples: form.examples
        .split("\n")
        .map((example) => example.trim())
        .filter(Boolean),
      createdAt: now,
      updatedAt: now,
    };

    addPrompt(record);
    setSubmitForm(EMPTY_SUBMIT_FORM);
    setShowSubmit(false);
    setSortBy("recent");
    setStatusMessage("Prompt submitted.");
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
          <MessageBar intent="success">
            <MessageBarBody>{statusMessage}</MessageBarBody>
          </MessageBar>
        </div>
      )}
    </div>
  );
}
