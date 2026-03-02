import * as React from "react";
import {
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
import { AGENT_CATALOG, AgentCatalogItem } from "../data/appCatalog";
import { getAllAgents, removeAgent, seedAgentsIfEmpty, subscribeAgents, updateAgent } from "../data/agentsStore";
import { useAppSettings } from "../hooks/useAppSettings";
import { useCurrentUser } from "../hooks/useCurrentUser";
import { AgentAttachmentRecord, AgentRecord, AgentSource } from "../models/agent";
import defaultAgentImage from "../assets/default-agent.jpg";
import AgentDetailsDialog from "./agents/AgentDetailsDialog";
import SubmitAgentPage from "./SubmitAgentPage";
import { DismissRegular } from "@fluentui/react-icons";
import { AGENT_DEPARTMENT_OPTIONS, AGENT_TAG_OPTIONS, COMMUNITY_DEPARTMENT, dedupeTags, normalizeDepartment, normalizeTag } from "../../data/taxonomy";

type SourceFilter = "all" | AgentSource;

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

function uid(seed?: string): string {
  if (seed) {
    const normalized = seed.toLowerCase().replace(/[^a-z0-9]+/g, "-");
    if (normalized) {
      return normalized;
    }
  }

  return crypto.randomUUID?.() ?? `${Date.now()}-${Math.random()}`;
}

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

function toCuratedSeed(item: AgentCatalogItem): AgentRecord {
  const now = new Date(0).toISOString();
  const short = item.short.trim();
  return {
    id: uid(item.id || item.name),
    name: item.name,
    short,
    longDescription: item.longDescription,
    iconUrl: item.iconUrl,
    screenshots: Array.isArray(item.screenshots) ? item.screenshots : [],
    prompts: Array.isArray(item.prompts) ? item.prompts : [],
    author: item.author,
    department: normalizeDepartment(item.department),
    source: item.source,
    requirements: Array.isArray(item.requirements) ? item.requirements : [],
    tags: dedupeTags(Array.isArray(item.tags) ? item.tags : []),
    agentUrl: item.agentUrl || "",
    createdByName: item.createdByName || item.author,
    createdByUpn: item.createdByUpn,
    createdAt: now,
    updatedAt: now,
    attachments: [],
  };
}

function sourceForAgent(agent: AgentRecord): AgentSource {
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
          <h3 id={`agent-${agent.id}`} className="agent-title">
            {agent.name}
          </h3>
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
  const [selectedAgentId, setSelectedAgentId] = React.useState<string | null>(null);
  const [editingAgent, setEditingAgent] = React.useState<AgentRecord | null>(null);

  const [query, setQuery] = React.useState("");
  const [tagFilter, setTagFilter] = React.useState("all");
  const [departmentFilter, setDepartmentFilter] = React.useState("all");
  const [sourceFilter, setSourceFilter] = React.useState<SourceFilter>("all");

  const [statusMessage, setStatusMessage] = React.useState<string | null>(null);
  const [statusIntent, setStatusIntent] = React.useState<"success" | "error">("success");

  const curatedSeed = React.useMemo(() => AGENT_CATALOG.map(toCuratedSeed), []);

  React.useEffect(() => {
    seedAgentsIfEmpty(curatedSeed);
    setAgents(getAllAgents());
    return subscribeAgents(() => setAgents(getAllAgents()));
  }, [curatedSeed]);

  React.useEffect(() => {
    if (!statusMessage) return;
    const timeoutId = window.setTimeout(() => setStatusMessage(null), 2800);
    return () => window.clearTimeout(timeoutId);
  }, [statusMessage]);

  const selectedAgent = React.useMemo(
    () => agents.find((agent) => agent.id === selectedAgentId) || null,
    [agents, selectedAgentId]
  );

  const adminUpnAllowlist = React.useMemo(() => {
    const upn = currentUser.upn.trim().toLowerCase();
    return upn ? [upn] : [];
  }, [currentUser.upn]);

  const isCurrentUserAdmin = React.useMemo(() => {
    const upn = currentUser.upn.trim().toLowerCase();
    return !!upn && adminUpnAllowlist.includes(upn);
  }, [adminUpnAllowlist, currentUser.upn]);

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
      if (tagFilter !== "all" && !normalizedAgentTags.some((tag) => tag.toLowerCase() === normalizeTag(tagFilter).toLowerCase())) {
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

  function showStatus(message: string, intent: "success" | "error") {
    setStatusMessage(message);
    setStatusIntent(intent);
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

    const validFiles = files.filter(isAllowedAttachment);
    if (validFiles.length === 0) {
      showStatus("Only image and PDF files are supported.", "error");
      return;
    }

    const now = new Date().toISOString();
    const createdByUpn = currentUser.upn.trim();
    const createdByName = currentUser.name.trim() || currentUser.upn.trim();

    const added: AgentAttachmentRecord[] = validFiles.map((file) => ({
      id: uid(`${agent.id}-${file.name}-${file.size}`),
      name: file.name,
      contentType: file.type || "application/octet-stream",
      url: URL.createObjectURL(file),
      size: file.size,
      uploadedAt: now,
      uploadedByUpn: createdByUpn,
      uploadedByName: createdByName,
    }));

    const updated = updateAgent(agent.id, {
      attachments: [...(agent.attachments || []), ...added],
    });

    if (!updated) {
      showStatus("Could not save attachments right now.", "error");
      return;
    }

    const rejectedCount = files.length - validFiles.length;
    if (rejectedCount > 0) {
      showStatus(`Added ${added.length} attachment(s). Skipped ${rejectedCount} unsupported file(s).`, "success");
    } else {
      showStatus(`Added ${added.length} attachment(s).`, "success");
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

  function deleteAgent(agent: AgentRecord) {
    if (!canManageAgent(agent)) {
      showStatus("You do not have permission to delete this agent.", "error");
      return;
    }
    const deleted = removeAgent(agent.id);
    if (!deleted) {
      showStatus("Could not delete this agent right now.", "error");
      return;
    }
    setSelectedAgentId((current) => (current === agent.id ? null : current));
    setEditingAgent((current) => (current?.id === agent.id ? null : current));
    showStatus("Agent deleted.", "success");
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
          {filteredAgents.length} result{filteredAgents.length === 1 ? "" : "s"}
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
                  setEditingAgent(null);
                  setSelectedAgentId(saved.id);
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
