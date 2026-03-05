import * as React from "react";
import {
  Badge,
  Body1,
  Button,
  Dialog,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
  Field,
  Input,
  MessageBar,
  MessageBarBody,
  Select,
  Title1,
  makeStyles,
} from "@fluentui/react-components";
import { DismissRegular } from "@fluentui/react-icons";
import { useAppSettings } from "../hooks/useAppSettings";
import { useCurrentUser } from "../hooks/useCurrentUser";
import { AgentAttachmentRecord, AgentRecord, AgentSource } from "../models/agent";
import defaultAgentImage from "../assets/default-agent.jpg";
import AgentDetailsDialog from "./agents/AgentDetailsDialog";
import SubmitAgentPage from "./SubmitAgentPage";
import {
  AGENT_DEPARTMENT_OPTIONS,
  AGENT_TAG_OPTIONS,
  COMMUNITY_DEPARTMENT,
  dedupeTags,
  normalizeDepartment,
} from "../../data/taxonomy";

type SourceFilter = "all" | AgentSource;

type AgentApiError = {
  error?: unknown;
};

const useStyles = makeStyles({
  root: {
    display: "grid",
    gap: "12px",
  },
  toolbar: {
    display: "grid",
    gap: "10px",
    gridTemplateColumns: "minmax(220px, 1fr) repeat(3, minmax(120px, 180px)) auto",
    alignItems: "end",
    "@media (max-width: 980px)": {
      gridTemplateColumns: "1fr 1fr",
    },
    "@media (max-width: 620px)": {
      gridTemplateColumns: "1fr",
    },
  },
  searchField: {
    minWidth: 0,
    "@media (max-width: 980px)": {
      gridColumn: "1 / -1",
    },
  },
  clearButton: {
    alignSelf: "stretch",
    "@media (max-width: 980px)": {
      gridColumn: "1 / -1",
      justifySelf: "start",
    },
  },
  status: {
    width: "min(460px, calc(100vw - 24px))",
  },
  editSurface: {
    width: "min(980px, calc(100vw - 24px))",
    maxWidth: "980px",
  },
});
const MAX_UPLOAD_BYTES = 4 * 1024 * 1024;

function hasAgentUrl(agent: AgentRecord): boolean {
  return !!agent.agentUrl.trim();
}

function isAllowedAttachment(file: File): boolean {
  const mime = (file.type || "").toLowerCase();
  if (mime.startsWith("image/")) return true;
  return file.name.toLowerCase().endsWith(".pdf");
}

function getSearchText(agent: AgentRecord): string {
  return [
    agent.name,
    agent.short,
    agent.tags.join(" "),
    agent.requirements.join(" "),
    agent.prompts.join(" "),
  ]
    .join(" ")
    .toLowerCase();
}

function normalizeSearchText(value: string): string {
  return value.trim().toLowerCase();
}

function dedupeDepartments(values: string[]): string[] {
  const seen = new Set<string>();
  const normalized: string[] = [];
  for (const value of values) {
    const department = normalizeDepartment(value);
    const key = department.toLowerCase();
    if (!department || seen.has(key)) continue;
    seen.add(key);
    normalized.push(department);
  }
  return normalized;
}

function toText(value: unknown): string {
  return typeof value === "string" ? value.trim() : "";
}

function toStringList(value: unknown): string[] {
  if (Array.isArray(value)) {
    return Array.from(
      new Set(
        value
          .map((item) => toText(item))
          .filter(Boolean)
      )
    );
  }

  const text = toText(value);
  if (!text) return [];

  if (text.startsWith("[") && text.endsWith("]")) {
    try {
      const parsed = JSON.parse(text) as unknown;
      if (Array.isArray(parsed)) {
        return Array.from(
          new Set(
            parsed
              .map((item) => toText(item))
              .filter(Boolean)
          )
        );
      }
    } catch {
      // Fall through to delimiter split.
    }
  }

  return Array.from(
    new Set(
      text
        .split(/[,\n]+/)
        .map((item) => item.trim())
        .filter(Boolean)
    )
  );
}

function normalizeAgentFromApi(raw: unknown): AgentRecord | null {
  if (!raw || typeof raw !== "object") return null;
  const item = raw as Record<string, unknown>;

  const id = toText(item.id);
  const name = toText(item.name);
  const short = toText(item.short);
  const agentUrl = toText(item.agentUrl);

  if (!id || !name || !short) return null;

  const createdAt = toText(item.createdAt) || new Date(0).toISOString();
  const updatedAt = toText(item.updatedAt) || createdAt;
  const sourceRaw = toText(item.source).toLowerCase();
  const isOfficial = item.isOfficial === true || sourceRaw === "official";
  const source: AgentSource = isOfficial
    ? "official"
    : sourceRaw === "community"
      ? "community"
      : "community";

  const department = normalizeDepartment(toText(item.department) || COMMUNITY_DEPARTMENT);
  const author = source === "official"
    ? toText(item.author) || toText(item.createdByName) || toText(item.createdByUpn) || "Official"
    : COMMUNITY_DEPARTMENT;

  const attachmentsValue = item.attachments;
  const attachments: AgentAttachmentRecord[] = Array.isArray(attachmentsValue)
    ? attachmentsValue
      .map((attachment, index) => {
        if (!attachment || typeof attachment !== "object") return null;
        const record = attachment as Record<string, unknown>;
        const nameValue = toText(record.name);
        const urlValue = toText(record.url);
        if (!nameValue || !urlValue) return null;
        return {
          id: toText(record.id) || `${id}-attachment-${index + 1}`,
          name: nameValue,
          contentType: toText(record.contentType) || "application/octet-stream",
          url: urlValue,
          size: typeof record.size === "number" ? record.size : undefined,
          uploadedAt: toText(record.uploadedAt) || updatedAt,
          uploadedByUpn: toText(record.uploadedByUpn) || toText(item.createdByUpn) || "unknown@unknown",
          uploadedByName: toText(record.uploadedByName) || toText(item.createdByName) || "Unknown",
        };
      })
      .filter((attachment): attachment is AgentAttachmentRecord => !!attachment)
    : [];

  return {
    id,
    name,
    short,
    longDescription: toText(item.longDescription) || undefined,
    iconUrl: toText(item.iconUrl) || undefined,
    screenshots: toStringList(item.screenshots),
    prompts: toStringList(item.prompts),
    author,
    department,
    source,
    requirements: toStringList(item.requirements),
    tags: dedupeTags(toStringList(item.tags)),
    agentUrl,
    isOfficial,
    createdByUpn: toText(item.createdByUpn) || undefined,
    createdByName: toText(item.createdByName) || undefined,
    createdAt,
    updatedAt,
    attachments,
  };
}

function sortByUpdated(items: AgentRecord[]): AgentRecord[] {
  return items
    .slice()
    .sort((a, b) => b.updatedAt.localeCompare(a.updatedAt) || b.createdAt.localeCompare(a.createdAt));
}

function sourceForAgent(agent: AgentRecord): AgentSource {
  if (agent.isOfficial === true) {
    return "official";
  }
  if (agent.source === "official" || agent.source === "community") {
    return agent.source;
  }
  if (normalizeDepartment(agent.department).toLowerCase() === COMMUNITY_DEPARTMENT.toLowerCase()) {
    return "community";
  }
  return "official";
}

function AgentCard({
  agent,
  defaultAgentImageUrl,
  onOpenAgent,
  onOpenDetails,
  onCopyLink,
}: {
  agent: AgentRecord;
  defaultAgentImageUrl?: string;
  onOpenAgent: (agent: AgentRecord) => void;
  onOpenDetails: (agent: AgentRecord) => void;
  onCopyLink: (agent: AgentRecord) => void;
}) {
  const icon = agent.iconUrl || defaultAgentImageUrl || defaultAgentImage;
  const isCommunity = sourceForAgent(agent) === "community";
  const displayTags = dedupeTags(agent.tags || []);

  return (
    <article className="agent-card" aria-labelledby={`agent-${agent.id}`}>
      <div className="agent-header">
        <img
          className="agent-avatar"
          src={icon}
          alt="Agent thumbnail"
          onError={(event) => {
            event.currentTarget.src = defaultAgentImage;
          }}
        />
        <div style={{ minWidth: 0 }}>
          <div style={{ display: "flex", alignItems: "center", gap: "8px", flexWrap: "wrap" }}>
            <h3 id={`agent-${agent.id}`} className="agent-title">
              {agent.name}
            </h3>
            {agent.isOfficial && (
              <Badge appearance="filled" color="success">
                Official
              </Badge>
            )}
          </div>
          <p className="agent-sub">{agent.short}</p>
          <div className="agent-meta small">
            <span>By {agent.author}</span>
          </div>
        </div>
      </div>

      <div className="agent-tags" style={{ marginTop: 4 }}>
        {isCommunity && <span className="agent-tag">Community</span>}
        {displayTags.map((tag) => (
          <span key={tag} className="agent-tag">
            {tag}
          </span>
        ))}
      </div>

      <div className="agent-actions">
        <Button appearance="primary" disabled={!hasAgentUrl(agent)} onClick={() => onOpenAgent(agent)}>
          Open agent
        </Button>
        <Button appearance="secondary" onClick={() => onOpenDetails(agent)}>
          Details
        </Button>
        <Button appearance="secondary" onClick={() => onCopyLink(agent)}>
          Copy link
        </Button>
      </div>

      {!hasAgentUrl(agent) && <div className="small">No link provided yet.</div>}
    </article>
  );
}

export default function AgentsPage() {
  const styles = useStyles();
  const currentUser = useCurrentUser();
  const { settings: appSettings } = useAppSettings();

  const [agents, setAgents] = React.useState<AgentRecord[]>([]);
  const [isLoadingAgents, setIsLoadingAgents] = React.useState(false);
  const [selectedAgentId, setSelectedAgentId] = React.useState<string | null>(null);
  const [editingAgent, setEditingAgent] = React.useState<AgentRecord | null>(null);

  const [query, setQuery] = React.useState("");
  const [tagFilter, setTagFilter] = React.useState("all");
  const [departmentFilter, setDepartmentFilter] = React.useState("all");
  const [sourceFilter, setSourceFilter] = React.useState<SourceFilter>("all");

  const [statusMessage, setStatusMessage] = React.useState<string | null>(null);
  const [statusIntent, setStatusIntent] = React.useState<"success" | "error">("success");
  const [isCurrentUserAdmin, setIsCurrentUserAdmin] = React.useState(false);
  const [markOfficialAgentId, setMarkOfficialAgentId] = React.useState<string | null>(null);

  const showStatus = React.useCallback((message: string, intent: "success" | "error") => {
    setStatusIntent(intent);
    setStatusMessage(message);
  }, []);

  const loadAgents = React.useCallback(
    async (options?: { silent?: boolean }) => {
      if (!options?.silent) {
        setIsLoadingAgents(true);
      }
      try {
        const response = await fetch("/api/agents", {
          headers: {
            "x-user-upn": currentUser.upn,
            "x-user-name": currentUser.name,
          },
        });
        const payload = (await response.json().catch(() => null)) as unknown;
        if (!response.ok) {
          const message =
            payload && typeof payload === "object" && typeof (payload as AgentApiError).error === "string"
              ? ((payload as AgentApiError).error as string)
              : "Could not load agents right now.";
          showStatus(message, "error");
          setAgents([]);
          return;
        }

        const next = Array.isArray(payload)
          ? payload
            .map((item) => normalizeAgentFromApi(item))
            .filter((item): item is AgentRecord => !!item)
          : [];
        setAgents(sortByUpdated(next));
      } catch {
        showStatus("Could not load agents right now.", "error");
        setAgents([]);
      } finally {
        if (!options?.silent) {
          setIsLoadingAgents(false);
        }
      }
    },
    [currentUser.name, currentUser.upn, showStatus]
  );

  React.useEffect(() => {
    void loadAgents();
  }, [loadAgents]);

  React.useEffect(() => {
    let isActive = true;

    async function loadMe() {
      try {
        const response = await fetch("/api/me", {
          headers: {
            "x-user-upn": currentUser.upn,
            "x-user-name": currentUser.name,
          },
        });
        if (!response.ok) {
          if (isActive) setIsCurrentUserAdmin(false);
          return;
        }
        const payload = (await response.json().catch(() => null)) as { isAdmin?: unknown } | null;
        if (isActive) {
          setIsCurrentUserAdmin(payload?.isAdmin === true);
        }
      } catch {
        if (isActive) setIsCurrentUserAdmin(false);
      }
    }

    void loadMe();
    return () => {
      isActive = false;
    };
  }, [currentUser.name, currentUser.upn]);

  React.useEffect(() => {
    if (!statusMessage) return;
    const timeoutId = window.setTimeout(() => setStatusMessage(null), 2800);
    return () => window.clearTimeout(timeoutId);
  }, [statusMessage]);

  const selectedAgent = React.useMemo(
    () => agents.find((agent) => agent.id === selectedAgentId) || null,
    [agents, selectedAgentId]
  );

  const tagOptions = React.useMemo(() => {
    const merged = dedupeTags([
      ...AGENT_TAG_OPTIONS,
      ...agents.flatMap((agent) => agent.tags || []),
    ]);
    return ["all", ...merged.sort((a, b) => a.localeCompare(b, undefined, { sensitivity: "base" }))];
  }, [agents]);

  const departmentOptions = React.useMemo(() => {
    const normalizedFromAgents = agents
      .map((agent) => normalizeDepartment(agent.department))
      .filter(Boolean);
    const fromSettings = Array.isArray(appSettings.departments) ? appSettings.departments : [];
    const merged = dedupeDepartments([...AGENT_DEPARTMENT_OPTIONS, ...fromSettings, ...normalizedFromAgents]);
    return ["all", ...merged.sort((a, b) => a.localeCompare(b, undefined, { sensitivity: "base" }))];
  }, [agents, appSettings.departments]);

  const filteredAgents = React.useMemo(() => {
    const normalizedQuery = normalizeSearchText(query);

    return agents.filter((agent) => {
      const source = sourceForAgent(agent);
      const normalizedAgentTags = dedupeTags(agent.tags || []);
      if (sourceFilter !== "all" && source !== sourceFilter) return false;
      if (tagFilter !== "all" && !normalizedAgentTags.some((tag) => tag.toLowerCase() === tagFilter.toLowerCase())) {
        return false;
      }
      if (
        departmentFilter !== "all" &&
        normalizeDepartment(agent.department).toLowerCase() !== normalizeDepartment(departmentFilter).toLowerCase()
      ) {
        return false;
      }
      if (!normalizedQuery) return true;
      return getSearchText(agent).includes(normalizedQuery);
    });
  }, [agents, departmentFilter, query, sourceFilter, tagFilter]);

  function mergeAgentIntoState(nextAgent: AgentRecord) {
    setAgents((current) => {
      const hasExisting = current.some((item) => item.id === nextAgent.id);
      const merged = hasExisting
        ? current.map((item) => (item.id === nextAgent.id ? nextAgent : item))
        : [nextAgent, ...current];
      return sortByUpdated(merged);
    });
  }

  function isCreator(agent: AgentRecord): boolean {
    const upn = currentUser.upn.trim().toLowerCase();
    const ownerUpn = (agent.createdByUpn || "").trim().toLowerCase();
    return !!upn && !!ownerUpn && upn === ownerUpn;
  }

  function canManageAgent(agent: AgentRecord): boolean {
    const source = sourceForAgent(agent);
    if (source === "official") {
      return isCurrentUserAdmin;
    }
    return isCurrentUserAdmin || isCreator(agent);
  }

  function openAgent(agent: AgentRecord) {
    const url = agent.agentUrl.trim();
    if (!url) {
      showStatus("No link provided yet.", "error");
      return;
    }

    window.open(url, "_blank", "noopener,noreferrer");
  }

  async function copyAgentLink(agent: AgentRecord) {
    const url = agent.agentUrl.trim();
    if (!url) {
      showStatus("No link provided yet.", "error");
      return;
    }

    try {
      await navigator.clipboard.writeText(url);
      showStatus("Copied agent link to clipboard.", "success");
    } catch {
      showStatus("Could not copy link in this context.", "error");
    }
  }

  async function copySamplePrompt(prompt: string) {
    try {
      await navigator.clipboard.writeText(prompt);
      showStatus("Copied prompt to clipboard.", "success");
    } catch {
      showStatus("Could not copy prompt in this context.", "error");
    }
  }

  async function addAgentAttachments(agent: AgentRecord, files: File[]) {
    const upn = currentUser.upn.trim().toLowerCase();
    const ownerUpn = (agent.createdByUpn || "").trim().toLowerCase();
    if (!upn || !ownerUpn || upn !== ownerUpn) {
      showStatus("Only the creator can add attachments to this agent.", "error");
      return;
    }

    const tooLarge = files.filter((file) => file.size > MAX_UPLOAD_BYTES);
    const validFiles = files.filter((file) => isAllowedAttachment(file) && file.size <= MAX_UPLOAD_BYTES);
    if (validFiles.length === 0) {
      showStatus(tooLarge.length > 0 ? "File too large (max 4MB)." : "Only image and PDF files are supported.", "error");
      return;
    }

    let latestAgent: AgentRecord | null = null;
    let uploadedCount = 0;
    for (const file of validFiles) {
      const formData = new FormData();
      formData.append("file", file, file.name);
      try {
        const response = await fetch(`/api/agents/${encodeURIComponent(agent.id)}/attachments`, {
          method: "POST",
          headers: {
            "x-user-upn": currentUser.upn,
            "x-user-name": currentUser.name,
          },
          body: formData,
        });
        const payload = (await response.json().catch(() => null)) as unknown;
        if (!response.ok) {
          const message =
            payload && typeof payload === "object" && typeof (payload as AgentApiError).error === "string"
              ? ((payload as AgentApiError).error as string)
              : "Could not upload attachment.";
          showStatus(message, "error");
          continue;
        }
        const normalized = normalizeAgentFromApi(payload);
        if (normalized) {
          latestAgent = normalized;
          mergeAgentIntoState(normalized);
        } else {
          await loadAgents({ silent: true });
        }
        uploadedCount += 1;
      } catch {
        showStatus("Could not upload attachment right now.", "error");
      }
    }

    if (latestAgent) {
      setSelectedAgentId(latestAgent.id);
    }
    const rejectedCount = files.length - validFiles.length;
    if (uploadedCount === 0) {
      return;
    }
    if (rejectedCount > 0) {
      showStatus(`Added ${uploadedCount} attachment(s). Skipped ${rejectedCount} unsupported file(s).`, "success");
    } else {
      showStatus(`Added ${uploadedCount} attachment(s).`, "success");
    }
  }

  function openEditAgent(agent: AgentRecord) {
    if (!canManageAgent(agent)) {
      showStatus("You do not have permission to edit this agent.", "error");
      return;
    }
    setSelectedAgentId(null);
    setEditingAgent(agent);
  }

  async function deleteAgent(agent: AgentRecord) {
    if (!canManageAgent(agent)) {
      showStatus("You do not have permission to delete this agent.", "error");
      return;
    }

    try {
      const response = await fetch(`/api/agents/${encodeURIComponent(agent.id)}`, {
        method: "DELETE",
        headers: {
          "x-user-upn": currentUser.upn,
          "x-user-name": currentUser.name,
        },
      });
      const payload = (await response.json().catch(() => null)) as AgentApiError | null;

      if (!response.ok) {
        const message = typeof payload?.error === "string" ? payload.error : "Could not delete this agent right now.";
        showStatus(message, "error");
        return;
      }

      setAgents((current) => current.filter((item) => item.id !== agent.id));
      setSelectedAgentId((current) => (current === agent.id ? null : current));
      setEditingAgent((current) => (current?.id === agent.id ? null : current));
      showStatus("Agent deleted.", "success");
    } catch {
      showStatus("Could not delete this agent right now.", "error");
    }
  }

  async function markAgentOfficial(agent: AgentRecord) {
    if (!isCurrentUserAdmin) {
      showStatus("Only admins can mark agents as official.", "error");
      return;
    }
    if (agent.isOfficial) {
      return;
    }

    setMarkOfficialAgentId(agent.id);
    try {
      const response = await fetch(`/api/agents/${encodeURIComponent(agent.id)}/official`, {
        method: "PATCH",
        headers: {
          "Content-Type": "application/json",
          "x-user-upn": currentUser.upn,
          "x-user-name": currentUser.name,
        },
        body: JSON.stringify({ isOfficial: true }),
      });
      const payload = (await response.json().catch(() => null)) as unknown;

      if (!response.ok) {
        const message =
          payload && typeof payload === "object" && typeof (payload as AgentApiError).error === "string"
            ? ((payload as AgentApiError).error as string)
            : "Could not update official status.";
        showStatus(message, "error");
        return;
      }

      const normalized = normalizeAgentFromApi(payload);
      if (normalized) {
        mergeAgentIntoState(normalized);
      } else {
        await loadAgents({ silent: true });
      }

      showStatus("Agent marked as official.", "success");
    } catch {
      showStatus("Could not update official status.", "error");
    } finally {
      setMarkOfficialAgentId(null);
    }
  }

  return (
    <div className={styles.root}>
      <div>
        <Title1 style={{ display: "block", marginBottom: 6 }}>Agent Catalog</Title1>
        <Body1 style={{ display: "block", marginBottom: 12 }}>
          Explore official and community agents across your tenant.
        </Body1>

        <div className={styles.toolbar}>
          <Field className={styles.searchField} label="Search">
            <Input
              value={query}
              onChange={(_, data) => setQuery(data.value)}
              placeholder="Search name, description, tags, requirements, or prompts"
            />
          </Field>

          <Field label="Tag">
            <Select value={tagFilter} onChange={(event) => setTagFilter(event.target.value)}>
              {tagOptions.map((option) => (
                <option key={option} value={option}>
                  {option === "all" ? "All tags" : option}
                </option>
              ))}
            </Select>
          </Field>

          <Field label="Department">
            <Select value={departmentFilter} onChange={(event) => setDepartmentFilter(event.target.value)}>
              {departmentOptions.map((option) => (
                <option key={option} value={option}>
                  {option === "all" ? "All departments" : option}
                </option>
              ))}
            </Select>
          </Field>

          <Field label="Source">
            <Select
              value={sourceFilter}
              onChange={(event) => setSourceFilter(event.target.value as SourceFilter)}
            >
              <option value="all">All sources</option>
              <option value="official">Official</option>
              <option value="community">Community</option>
            </Select>
          </Field>

          <Button
            className={styles.clearButton}
            appearance="secondary"
            onClick={() => {
              setQuery("");
              setTagFilter("all");
              setDepartmentFilter("all");
              setSourceFilter("all");
            }}
          >
            Clear
          </Button>
        </div>

        <Body1 className="prompt-results-meta" style={{ display: "block", marginBottom: 8 }}>
          {isLoadingAgents
            ? "Loading agents..."
            : `${filteredAgents.length} result${filteredAgents.length === 1 ? "" : "s"}`}
        </Body1>
      </div>

      <div className="agent-grid" style={{ columnGap: 20, rowGap: 20, alignItems: "start" }}>
        {filteredAgents.map((agent) => (
          <div key={agent.id} style={{ paddingBottom: 10 }}>
            <AgentCard
              agent={agent}
              defaultAgentImageUrl={appSettings.defaultAgentImageUrl}
              onOpenAgent={openAgent}
              onOpenDetails={(item) => setSelectedAgentId(item.id)}
              onCopyLink={copyAgentLink}
            />
          </div>
        ))}
      </div>

      <AgentDetailsDialog
        open={!!selectedAgent}
        agent={selectedAgent}
        defaultAgentImageUrl={appSettings.defaultAgentImageUrl}
        currentUser={currentUser}
        onClose={() => setSelectedAgentId(null)}
        onOpenAgent={openAgent}
        onCopyLink={copyAgentLink}
        onCopyPrompt={copySamplePrompt}
        onAddAttachments={addAgentAttachments}
        canManage={!!selectedAgent && canManageAgent(selectedAgent)}
        isAdmin={isCurrentUserAdmin}
        isMarkOfficialLoading={markOfficialAgentId === selectedAgent?.id}
        onMarkOfficial={markAgentOfficial}
        onEdit={openEditAgent}
        onDelete={deleteAgent}
      />

      <Dialog
        open={!!editingAgent}
        modalType="modal"
        onOpenChange={(_, data) => {
          if (!data.open) {
            setEditingAgent(null);
          }
        }}
      >
        <DialogSurface className={styles.editSurface}>
          <DialogBody>
            <DialogTitle
              action={
                <Button appearance="subtle" icon={<DismissRegular />} aria-label="Close" onClick={() => setEditingAgent(null)} />
              }
            >
              Edit Agent
            </DialogTitle>
            <DialogContent>
              <SubmitAgentPage
                mode="edit"
                embedded
                initialAgent={editingAgent}
                onCancel={() => setEditingAgent(null)}
                onSaved={(saved) => {
                  const normalized = normalizeAgentFromApi(saved);
                  if (normalized) {
                    mergeAgentIntoState(normalized);
                    setSelectedAgentId(normalized.id);
                  } else {
                    void loadAgents({ silent: true });
                  }
                  setEditingAgent(null);
                  showStatus("Agent updated.", "success");
                }}
              />
            </DialogContent>
          </DialogBody>
        </DialogSurface>
      </Dialog>

      {statusMessage && (
        <div className={styles.status} role="status" aria-live="polite">
          <MessageBar intent={statusIntent}>
            <MessageBarBody>{statusMessage}</MessageBarBody>
          </MessageBar>
        </div>
      )}
    </div>
  );
}
