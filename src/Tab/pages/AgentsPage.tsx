import * as React from "react";
import {
  Body1,
  MessageBar,
  MessageBarBody,
  Tab,
  TabList,
  Title1,
} from "@fluentui/react-components";
import { DocumentRegular, ImageRegular } from "@fluentui/react-icons";
import { AGENT_CATALOG, AgentCatalogItem } from "../data/appCatalog";
import { getAllAgents, seedAgentsIfEmpty, subscribeAgents } from "../data/agentsStore";
import { AgentRecord } from "../models/agent";
import defaultAgentImage from "../assets/default-agent.jpg";

type SourceFilter = "all" | "curated" | "community";

function uid(seed: string): string {
  const normalized = seed.toLowerCase().replace(/[^a-z0-9]+/g, "-");
  return normalized || `${Date.now()}`;
}

function hasAgentUrl(agent: AgentRecord): boolean {
  return !!agent.agentUrl?.trim();
}

function isImageAttachment(contentType: string): boolean {
  return (contentType || "").toLowerCase().startsWith("image/");
}

function getAgentSource(agent: AgentRecord): "curated" | "community" {
  return agent.source === "curated" ? "curated" : "community";
}

function toCuratedSeed(item: AgentCatalogItem): AgentRecord {
  const now = new Date(0).toISOString();
  return {
    id: uid(item.id || item.name),
    name: item.name,
    short: item.short,
    author: item.author,
    agentUrl: item.agentUrl,
    screenshots: item.screenshots,
    prompts: item.prompts,
    requirements: item.requirements,
    tags: item.tags,
    images: [],
    attachments: [],
    source: "curated",
    createdByUpn: "curated@system",
    createdByName: item.author,
    createdAt: now,
    updatedAt: now,
  };
}

function AgentCard({
  agent,
  onOpenDetails,
  onOpenAgent,
  onCopyLink,
  onShareLink,
}: {
  agent: AgentRecord;
  onOpenDetails: (a: AgentRecord) => void;
  onOpenAgent: (a: AgentRecord) => void;
  onCopyLink: (a: AgentRecord) => void;
  onShareLink: (a: AgentRecord) => void;
}) {
  const canOpen = hasAgentUrl(agent);
  const screenshots = agent.screenshots.length > 0 ? agent.screenshots : [defaultAgentImage];

  return (
    <article className="agent-card" aria-labelledby={agent.id}>
      <div className="agent-header">
        <img className="agent-avatar" src={screenshots[0]} alt="screenshot" />
        <div style={{ flex: 1 }}>
          <h3 id={agent.id} className="agent-title">
            {agent.name}
          </h3>
          <p className="agent-sub">{agent.short}</p>
          <div className="agent-meta small">
            <span className="small">By {agent.author}</span>
          </div>
          <div className="agent-tags" style={{ marginTop: 8 }}>
            {agent.tags.map((tag) => (
              <span key={tag} className="agent-tag">
                {tag}
              </span>
            ))}
          </div>
        </div>
      </div>

      <div className="agent-screenshots">
        {screenshots.map((screenshot, index) => (
          <img key={index} src={screenshot} alt={`${agent.name} screenshot ${index + 1}`} />
        ))}
      </div>

      <div className="agent-actions">
        <button className="btn" onClick={() => onOpenAgent(agent)} disabled={!canOpen}>
          Open agent
        </button>
        <button className="btn btn-ghost" onClick={() => onCopyLink(agent)}>
          Copy link
        </button>
        <button className="btn btn-ghost" onClick={() => onShareLink(agent)}>
          Share
        </button>
        <button className="btn btn-ghost" onClick={() => onOpenDetails(agent)}>
          View details
        </button>
      </div>
      {!canOpen && (
        <div className="small" style={{ marginTop: 6 }}>
          No link provided yet.
        </div>
      )}
    </article>
  );
}

export default function AgentsPage() {
  const [query, setQuery] = React.useState("");
  const [sourceFilter, setSourceFilter] = React.useState<SourceFilter>("all");
  const [agents, setAgents] = React.useState<AgentRecord[]>([]);
  const [modalAgent, setModalAgent] = React.useState<AgentRecord | null>(null);
  const [thumbIndex, setThumbIndex] = React.useState(0);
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
    const timeoutId = window.setTimeout(() => setStatusMessage(null), 2600);
    return () => window.clearTimeout(timeoutId);
  }, [statusMessage]);

  React.useEffect(() => {
    function onKey(event: KeyboardEvent) {
      if (event.key === "Escape") setModalAgent(null);
    }

    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, []);

  const filtered = React.useMemo(() => {
    const normalizedQuery = query.trim().toLowerCase();

    const bySource = agents.filter((agent) => {
      if (sourceFilter === "all") return true;
      return getAgentSource(agent) === sourceFilter;
    });

    if (!normalizedQuery) return bySource;

    return bySource.filter((agent) => {
      const haystack = [
        agent.name,
        agent.short,
        agent.author,
        agent.tags.join(" "),
        getAgentSource(agent),
      ]
        .join(" ")
        .toLowerCase();

      return haystack.includes(normalizedQuery);
    });
  }, [agents, query, sourceFilter]);

  function showStatus(message: string, intent: "success" | "error") {
    setStatusMessage(message);
    setStatusIntent(intent);
  }

  function openModal(agent: AgentRecord) {
    setModalAgent(agent);
    setThumbIndex(0);
  }

  function openAgent(agent: AgentRecord) {
    const agentUrl = (agent.agentUrl || "").trim();
    if (!agentUrl) {
      showStatus("No link provided yet.", "error");
      return;
    }

    window.open(agentUrl, "_blank", "noopener,noreferrer");
  }

  async function copyAgentLink(agent: AgentRecord) {
    const agentUrl = (agent.agentUrl || "").trim();
    if (!agentUrl) {
      showStatus("No link provided yet.", "error");
      return;
    }

    try {
      await navigator.clipboard.writeText(agentUrl);
      showStatus("Copied agent link to clipboard.", "success");
    } catch {
      showStatus("Could not copy link in this context.", "error");
    }
  }

  async function shareAgentLink(agent: AgentRecord) {
    const agentUrl = (agent.agentUrl || "").trim();
    if (!agentUrl) {
      showStatus("No link provided yet.", "error");
      return;
    }

    try {
      await navigator.clipboard.writeText(agentUrl);
      showStatus("Share link copied to clipboard.", "success");
    } catch {
      showStatus("Could not copy share link in this context.", "error");
    }
  }

  return (
    <div>
      <div style={{ marginBottom: 12 }}>
        <Title1 style={{ display: "block", marginBottom: 6 }}>Agent Catalog</Title1>
        <Body1 style={{ display: "block", marginBottom: 12 }}>
          Explore curated and community agents across your tenant.
        </Body1>

        <div className="agent-toolbar">
          <input
            className="agent-search"
            placeholder="Search agents, tags or descriptions"
            value={query}
            onChange={(event) => setQuery(event.target.value)}
          />
          <div style={{ display: "flex", gap: 8 }}>
            <button className="btn btn-ghost" onClick={() => setQuery("")}>
              Clear
            </button>
            <button
              className="btn"
              onClick={() => showStatus("Advanced filters are not yet implemented in this sample.", "success")}
            >
              Advanced filters
            </button>
          </div>
        </div>

        <TabList
          selectedValue={sourceFilter}
          onTabSelect={(_, data) => setSourceFilter(data.value as SourceFilter)}
        >
          <Tab value="all">All</Tab>
          <Tab value="curated">Curated</Tab>
          <Tab value="community">Community</Tab>
        </TabList>
      </div>

      <div className="agent-grid">
        {filtered.map((agent) => (
          <AgentCard
            key={agent.id}
            agent={agent}
            onOpenDetails={openModal}
            onOpenAgent={openAgent}
            onCopyLink={copyAgentLink}
            onShareLink={shareAgentLink}
          />
        ))}
      </div>

      {modalAgent && (
        <div
          className="modal-backdrop"
          role="dialog"
          aria-modal
          aria-label={`Details for ${modalAgent.name}`}
          onClick={(event) => {
            if (event.target === event.currentTarget) setModalAgent(null);
          }}
        >
          <div className="modal">
            <div style={{ position: "absolute", right: 6, top: 6 }}>
              <button className="modal-close" onClick={() => setModalAgent(null)}>
                ✕
              </button>
            </div>
            <div className="modal-left">
              {(() => {
                const modalScreenshots =
                  modalAgent.screenshots.length > 0 ? modalAgent.screenshots : [defaultAgentImage];
                const currentImage = modalScreenshots[thumbIndex] || modalScreenshots[0];

                return (
                  <>
                    <img className="modal-screenshot" src={currentImage} alt={`${modalAgent.name} screenshot`} />
                    <div className="modal-thumbs">
                      {modalScreenshots.map((screenshot, index) => (
                        <img
                          key={index}
                          src={screenshot}
                          className={`modal-thumb ${index === thumbIndex ? "active" : ""}`}
                          onClick={() => setThumbIndex(index)}
                          alt={`thumb ${index + 1}`}
                        />
                      ))}
                    </div>
                  </>
                );
              })()}

              <div style={{ marginTop: 6 }}>
                <div className="small">Description</div>
                <div style={{ marginTop: 6 }}>{modalAgent.short}</div>
                <div className="small" style={{ marginTop: 10 }}>
                  Requirements
                </div>
                {modalAgent.requirements.length > 0 ? (
                  <ul>
                    {modalAgent.requirements.map((requirement) => (
                      <li key={requirement} className="small">
                        {requirement}
                      </li>
                    ))}
                  </ul>
                ) : (
                  <div className="small" style={{ marginTop: 6 }}>
                    No requirements listed.
                  </div>
                )}
              </div>
            </div>

            <div className="modal-right">
              <h2 style={{ marginTop: 0 }}>{modalAgent.name}</h2>
              <div className="small">By {modalAgent.author}</div>
              <div style={{ marginTop: 12 }}>
                {modalAgent.tags.map((tag) => (
                  <span key={tag} className="agent-tag" style={{ marginRight: 6 }}>
                    {tag}
                  </span>
                ))}
              </div>

              <div className="agent-actions" style={{ marginTop: 14 }}>
                <button className="btn" onClick={() => openAgent(modalAgent)} disabled={!hasAgentUrl(modalAgent)}>
                  Open agent
                </button>
                <button className="btn btn-ghost" onClick={() => copyAgentLink(modalAgent)}>
                  Copy link
                </button>
                <button className="btn btn-ghost" onClick={() => shareAgentLink(modalAgent)}>
                  Share
                </button>
              </div>
              {!hasAgentUrl(modalAgent) && (
                <div className="small" style={{ marginTop: 6 }}>
                  No link provided yet.
                </div>
              )}

              <div style={{ marginTop: 16 }}>
                <div className="small">Attachments</div>
                {Array.isArray(modalAgent.attachments) && modalAgent.attachments.length > 0 ? (
                  <ul className="prompt-attachments-list" style={{ marginTop: 8 }}>
                    {modalAgent.attachments.map((attachment, index) => (
                      <li key={`${attachment.name}-${attachment.url}-${index}`} className="prompt-attachment-item">
                        <div className="prompt-attachment-main" style={{ display: "flex", alignItems: "center", gap: 8 }}>
                          {isImageAttachment(attachment.contentType) ? (
                            <ImageRegular fontSize={16} />
                          ) : (
                            <DocumentRegular fontSize={16} />
                          )}
                          <span className="small" style={{ whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>
                            {attachment.name}
                          </span>
                        </div>
                        <a href={attachment.url} target="_blank" rel="noreferrer" className="prompt-attachment-link">
                          Open
                        </a>
                      </li>
                    ))}
                  </ul>
                ) : (
                  <div className="small" style={{ marginTop: 6 }}>
                    No attachments yet.
                  </div>
                )}
              </div>

              <div style={{ marginTop: 16 }}>
                <div className="small">Sample prompts</div>
                <div className="prompt-list">
                  {modalAgent.prompts.length > 0 ? (
                    modalAgent.prompts.map((prompt, index) => (
                      <div className="prompt-item" key={index}>
                        <div style={{ flex: 1 }}>{prompt}</div>
                        <div style={{ display: "flex", gap: 8 }}>
                          <button
                            className="btn btn-ghost"
                            onClick={async () => {
                              try {
                                await navigator.clipboard.writeText(prompt);
                                showStatus("Copied prompt to clipboard.", "success");
                              } catch {
                                showStatus("Could not copy prompt in this context.", "error");
                              }
                            }}
                          >
                            Copy
                          </button>
                        </div>
                      </div>
                    ))
                  ) : (
                    <div className="prompt-item">
                      <div className="small">No sample prompts yet.</div>
                    </div>
                  )}
                </div>
              </div>
            </div>
          </div>
        </div>
      )}

      {statusMessage && (
        <div className="toast-container" role="status" aria-live="polite">
          <MessageBar intent={statusIntent}>
            <MessageBarBody>{statusMessage}</MessageBarBody>
          </MessageBar>
        </div>
      )}
    </div>
  );
}
