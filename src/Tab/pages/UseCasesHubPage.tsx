import * as React from "react";
import { Title1, Body1 } from "@fluentui/react-components";

type UseCase = {
  id: string;
  title: string;
  description: string;
  icon: string;
  color: string;
  tags: string[];
  action: "understanding" | "submit" | "mine" | "all";
};

const USE_CASES: UseCase[] = [
  {
    id: "uc-1",
    title: "Understanding Use Cases",
    description: "Learn how to write strong use cases, avoid duplicates, and what's coming next (agents, search, etc.).",
    icon: "📚",
    color: "#6264A7",
    tags: ["Learning", "Guidelines"],
    action: "understanding"
  },
  {
    id: "uc-2",
    title: "Submit Use Case",
    description: "Submit a new use case with consistent fields so others can learn and reuse.",
    icon: "✍️",
    color: "#107C10",
    tags: ["Create", "Contribute"],
    action: "submit"
  },
  {
    id: "uc-3",
    title: "My Use Cases",
    description: "View what you've submitted and add more context later (no edits, just additions later).",
    icon: "👤",
    color: "#0078D4",
    tags: ["Personal", "Manage"],
    action: "mine"
  },
  {
    id: "uc-4",
    title: "View All Use Cases",
    description: "Browse everything that's been submitted to learn and avoid duplicates.",
    icon: "🔍",
    color: "#DA3B01",
    tags: ["Community", "Explore"],
    action: "all"
  }
];

function UseCaseCard({ useCase, onOpen }: { useCase: UseCase; onOpen: (action: UseCase["action"]) => void }) {
  return (
    <article
      className="usecase-card"
      aria-labelledby={useCase.id}
      style={{ cursor: "pointer" }}
      role="button"
      tabIndex={0}
      onClick={() => onOpen(useCase.action)}
      onKeyDown={(event) => {
        if (event.key === "Enter" || event.key === " ") {
          event.preventDefault();
          onOpen(useCase.action);
        }
      }}
    >
      <div className="usecase-header">
        <div
          className="usecase-icon"
          style={{
            display: "flex",
            alignItems: "center",
            justifyContent: "center",
            fontSize: "2rem",
            background: useCase.color,
            color: "white",
          }}
        >
          {useCase.icon}
        </div>
        <div style={{ minWidth: 0, flex: 1 }}>
          <h3 id={useCase.id} className="usecase-title">{useCase.title}</h3>
          <p className="usecase-desc" style={{ marginTop: 4 }}>{useCase.description}</p>
          <div className="usecase-tags" style={{ marginTop: 10 }}>
            {useCase.tags.map(t => (
              <span key={t} className="usecase-tag" style={{ backgroundColor: useCase.color + "14", color: useCase.color }}>
                {t}
              </span>
            ))}
          </div>
        </div>
      </div>

      <div className="usecase-actions" style={{ marginTop: 12 }}>
        <button
          className="usecase-open-button"
          style={{ background: useCase.color, flex: 1 }}
          onClick={(event) => {
            event.stopPropagation();
            onOpen(useCase.action);
          }}
        >
          Open
        </button>
      </div>
    </article>
  );
}

export default function UseCasesHubPage(props: {
  onGo: (dest: "understanding" | "submit" | "mine" | "all") => void;
}) {
  return (
    <div className="usecase-hub-root">
      <div style={{ marginBottom: 12 }}>
        <Title1 as="h1" style={{ margin: 0 }}>
          Use Cases Hub
        </Title1>
        <Body1 as="p" style={{ margin: "6px 0 12px 0" }}>
          Capture, share, and explore real-world Copilot use cases across the business.
        </Body1>
      </div>

      <div className="usecase-grid">
        {USE_CASES.map(useCase => (
          <UseCaseCard
            key={useCase.id}
            useCase={useCase}
            onOpen={(action) => props.onGo(action)}
          />
        ))}
      </div>
    </div>
  );
}
