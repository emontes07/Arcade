import * as React from "react";
import {
  Body1,
  Button,
  Dropdown,
  Field,
  Input,
  MessageBar,
  MessageBarBody,
  Option,
  makeStyles,
  Title2,
} from "@fluentui/react-components";
import { getAllUseCases, subscribeUseCases, toggleUseCaseVote } from "../data/useCasesStore";
import { UseCaseCategory, UseCaseFunction, UseCaseRecord } from "../models/useCase";
import { useCurrentUser } from "../hooks/useCurrentUser";
import UseCaseCard from "./usecases/UseCaseCard";
import UseCaseDetailsDialog from "./usecases/UseCaseDetailsDialog";

type SortBy = "recent" | "oldest" | "name";
type ProviderMode = "local" | "sharepoint" | "unknown";
type ApiErrorPayload = { error?: string };

const SORT_OPTIONS: Array<{ value: SortBy; label: string }> = [
  { value: "recent", label: "Most recent" },
  { value: "oldest", label: "Oldest first" },
  { value: "name", label: "Name A-Z" },
];

const useStyles = makeStyles({
  root: {
    display: "grid",
    gap: "14px",
  },
  header: {
    display: "flex",
    justifyContent: "space-between",
    alignItems: "flex-start",
    gap: "12px",
  },
  headerText: {
    display: "grid",
    gap: "4px",
    minWidth: 0,
  },
  toolbar: {
    display: "grid",
    gap: "10px",
  },
  filtersRow: {
    display: "flex",
    flexWrap: "wrap",
    alignItems: "flex-end",
    gap: "10px",
  },
  searchField: {
    flex: "1 1 300px",
    minWidth: "260px",
  },
  filterField: {
    flex: "1 1 200px",
    minWidth: "180px",
  },
  clearRow: {
    display: "flex",
    justifyContent: "flex-end",
  },
  clearAction: {
    alignSelf: "flex-end",
  },
  list: {
    display: "grid",
    gap: "12px",
  },
  empty: {
    padding: "14px 0",
  },
});

function normalize(value: string): string {
  return value.trim().toLowerCase();
}

function normalizeProviderMode(value: string | null): ProviderMode {
  const normalized = (value || "").trim().toLowerCase();
  if (normalized === "local" || normalized === "sharepoint") {
    return normalized;
  }
  return "unknown";
}

function toTimestamp(value: string): number {
  const parsed = new Date(value).getTime();
  return Number.isFinite(parsed) ? parsed : 0;
}

function uniqueFunctions(items: UseCaseRecord[]): UseCaseFunction[] {
  return Array.from(new Set(items.map((item) => item.function))).sort();
}

function uniqueCategories(items: UseCaseRecord[]): UseCaseCategory[] {
  return Array.from(new Set(items.map((item) => item.category))).sort();
}

function sortItems(items: UseCaseRecord[], sortBy: SortBy): UseCaseRecord[] {
  const copy = items.slice();
  if (sortBy === "oldest") {
    copy.sort((a, b) => toTimestamp(a.createdAt) - toTimestamp(b.createdAt));
    return copy;
  }
  if (sortBy === "name") {
    copy.sort((a, b) => a.useCaseName.localeCompare(b.useCaseName));
    return copy;
  }
  copy.sort((a, b) => toTimestamp(b.createdAt) - toTimestamp(a.createdAt));
  return copy;
}

export default function ViewAllUseCasesPage(props: { onBack: () => void }) {
  const styles = useStyles();
  const currentUser = useCurrentUser();
  const [query, setQuery] = React.useState("");
  const [functionFilter, setFunctionFilter] = React.useState("all");
  const [categoryFilter, setCategoryFilter] = React.useState("all");
  const [sortBy, setSortBy] = React.useState<SortBy>("recent");
  const [items, setItems] = React.useState<UseCaseRecord[]>([]);
  const [selected, setSelected] = React.useState<UseCaseRecord | null>(null);
  const [statusMessage, setStatusMessage] = React.useState<string | null>(null);
  const [statusIntent, setStatusIntent] = React.useState<"success" | "error">("success");
  const [providerMode, setProviderMode] = React.useState<ProviderMode>("unknown");

  const loadUseCasesFromApi = React.useCallback(async () => {
    const response = await fetch("/api/usecases");
    const headerMode = normalizeProviderMode(response.headers.get("x-data-provider"));
    if (headerMode !== "unknown" && headerMode !== providerMode) {
      setProviderMode(headerMode);
    }

    const payload = (await response.json().catch(() => null)) as UseCaseRecord[] | ApiErrorPayload | null;
    if (!response.ok) {
      const message = payload && !Array.isArray(payload) && typeof payload.error === "string"
        ? payload.error
        : "Could not load use cases.";
      throw new Error(message);
    }

    setItems(Array.isArray(payload) ? payload : []);
  }, [providerMode]);

  React.useEffect(() => {
    let cancelled = false;

    async function detectProviderMode() {
      try {
        const configResponse = await fetch("/api/config");
        let mode: ProviderMode = "unknown";
        if (configResponse.ok) {
          const payload = (await configResponse.json().catch(() => null)) as { dataProvider?: string } | null;
          mode = normalizeProviderMode(payload?.dataProvider ?? null);
        }
        if (mode === "unknown") {
          const probe = await fetch("/api/usecases");
          mode = normalizeProviderMode(probe.headers.get("x-data-provider"));
        }
        if (!cancelled) {
          setProviderMode(mode === "unknown" ? "local" : mode);
        }
      } catch {
        if (!cancelled) setProviderMode("local");
      }
    }

    void detectProviderMode();
    return () => {
      cancelled = true;
    };
  }, []);

  React.useEffect(() => {
    if (providerMode === "unknown") {
      setItems([]);
      return;
    }

    if (providerMode === "sharepoint") {
      void loadUseCasesFromApi().catch((error) => {
        setStatusMessage(error instanceof Error ? error.message : "Could not load use cases.");
        setStatusIntent("error");
      });
      return;
    }

    setItems(getAllUseCases());
    return subscribeUseCases(() => setItems(getAllUseCases()));
  }, [providerMode, loadUseCasesFromApi]);

  React.useEffect(() => {
    if (!selected) return;
    const refreshed = items.find((item) => item.id === selected.id) || null;
    if (!refreshed) {
      setSelected(null);
      return;
    }
    if (refreshed !== selected) {
      setSelected(refreshed);
    }
  }, [items, selected]);

  React.useEffect(() => {
    if (!statusMessage) return;
    const timeoutId = window.setTimeout(() => setStatusMessage(null), 2200);
    return () => window.clearTimeout(timeoutId);
  }, [statusMessage]);

  const functionOptions = React.useMemo(() => uniqueFunctions(items), [items]);
  const categoryOptions = React.useMemo(() => uniqueCategories(items), [items]);

  const filtered = React.useMemo(() => {
    const q = normalize(query);

    const searched = items.filter((item) => {
      if (!q) return true;
      return normalize(
        [
          item.useCaseName,
          item.function,
          item.category,
          item.technology || "",
          item.challenge,
          item.solution,
          item.promptActivity,
          item.createdByName || "",
          item.createdByUpn || "",
        ].join(" ")
      ).includes(q);
    });

    const byFunction =
      functionFilter === "all"
        ? searched
        : searched.filter((item) => item.function === functionFilter);
    const byCategory =
      categoryFilter === "all"
        ? byFunction
        : byFunction.filter((item) => item.category === categoryFilter);

    return sortItems(byCategory, sortBy);
  }, [items, query, functionFilter, categoryFilter, sortBy]);

  function normalizeUpn(value: string): string {
    return (value || "").trim().toLowerCase();
  }

  async function onToggleVote(useCase: UseCaseRecord) {
    const voterUpn = normalizeUpn(currentUser.upn);
    if (!voterUpn) {
      setStatusMessage("Could not determine your account for voting.");
      setStatusIntent("error");
      return;
    }

    const before = Array.isArray(useCase.votersUpn)
      ? useCase.votersUpn.map((value) => normalizeUpn(value)).filter(Boolean)
      : [];
    const wasVoted = before.includes(voterUpn);
    if (providerMode === "sharepoint") {
      try {
        const response = await fetch(`/api/usecases/${encodeURIComponent(useCase.id)}/vote`, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ voterUpn }),
        });
        const headerMode = normalizeProviderMode(response.headers.get("x-data-provider"));
        if (headerMode !== "unknown" && headerMode !== providerMode) {
          setProviderMode(headerMode);
        }
        const payload = (await response.json().catch(() => null)) as UseCaseRecord | ApiErrorPayload | null;
        if (!response.ok || !payload || Array.isArray(payload)) {
          const message = payload && typeof payload === "object" && "error" in payload
            ? payload.error
            : "Could not update vote right now.";
          setStatusMessage(message || "Could not update vote right now.");
          setStatusIntent("error");
          return;
        }

        const updated = payload as UseCaseRecord;
        setItems((current) => current.map((item) => (item.id === updated.id ? updated : item)));
        setSelected((current) => (current?.id === updated.id ? updated : current));
        setStatusMessage(wasVoted ? "Vote removed." : "Upvoted.");
        setStatusIntent("success");
        return;
      } catch {
        setStatusMessage("Could not update vote right now.");
        setStatusIntent("error");
        return;
      }
    }

    const updated = toggleUseCaseVote(useCase.id, voterUpn);

    if (!updated) {
      setStatusMessage("Could not update vote right now.");
      setStatusIntent("error");
      return;
    }

    setStatusMessage(wasVoted ? "Vote removed." : "Upvoted.");
    setStatusIntent("success");
  }

  return (
    <div className={styles.root}>
      <div className={styles.header}>
        <div className={styles.headerText}>
          <Title2 style={{ margin: 0 }}>
            View All Use Cases
          </Title2>
          <Body1 style={{ margin: 0 }}>
            Browse use cases, filter quickly, and open details before submitting a duplicate.
          </Body1>
        </div>
        <Button appearance="secondary" onClick={props.onBack}>
          Back
        </Button>
      </div>

      <div className={styles.toolbar}>
        <div className={styles.filtersRow}>
          <Field label="Search" className={styles.searchField}>
            <Input
              value={query}
              onChange={(_, data) => setQuery(data.value)}
              placeholder="Search name, challenge, prompt, function..."
            />
          </Field>

          <Field label="Function" className={styles.filterField}>
            <Dropdown
              selectedOptions={[functionFilter]}
              value={functionFilter === "all" ? "All functions" : functionFilter}
              onOptionSelect={(_, data) => setFunctionFilter(data.optionValue || "all")}
            >
              <Option value="all">All functions</Option>
              {functionOptions.map((value) => (
                <Option key={value} value={value}>
                  {value}
                </Option>
              ))}
            </Dropdown>
          </Field>

          <Field label="Category" className={styles.filterField}>
            <Dropdown
              selectedOptions={[categoryFilter]}
              value={categoryFilter === "all" ? "All categories" : categoryFilter}
              onOptionSelect={(_, data) => setCategoryFilter(data.optionValue || "all")}
            >
              <Option value="all">All categories</Option>
              {categoryOptions.map((value) => (
                <Option key={value} value={value}>
                  {value}
                </Option>
              ))}
            </Dropdown>
          </Field>

          <Field label="Sort" className={styles.filterField}>
            <Dropdown
              selectedOptions={[sortBy]}
              value={SORT_OPTIONS.find((option) => option.value === sortBy)?.label || "Most recent"}
              onOptionSelect={(_, data) => setSortBy((data.optionValue as SortBy) || "recent")}
            >
              {SORT_OPTIONS.map((option) => (
                <Option key={option.value} value={option.value}>
                  {option.label}
                </Option>
              ))}
            </Dropdown>
          </Field>
        </div>

        <div className={styles.clearRow}>
          <Button
            className={styles.clearAction}
            appearance="secondary"
            onClick={() => {
              setQuery("");
              setFunctionFilter("all");
              setCategoryFilter("all");
              setSortBy("recent");
            }}
          >
            Clear
          </Button>
        </div>
      </div>

      <div className={styles.list}>
        {filtered.length === 0 ? (
          <Body1 className={styles.empty}>No use cases found.</Body1>
        ) : (
          filtered.map((useCase) => (
            <UseCaseCard
              key={useCase.id}
              useCase={useCase}
              onToggleVote={onToggleVote}
              currentUserUpn={currentUser.upn}
              onDetails={setSelected}
            />
          ))
        )}
      </div>

      <UseCaseDetailsDialog
        open={!!selected}
        useCase={selected}
        onOpenChange={(open) => {
          if (!open) setSelected(null);
        }}
        onToggleVote={onToggleVote}
        currentUserUpn={currentUser.upn}
        currentUserName={currentUser.name}
      />

      {statusMessage && (
        <MessageBar intent={statusIntent}>
          <MessageBarBody>{statusMessage}</MessageBarBody>
        </MessageBar>
      )}
    </div>
  );
}
