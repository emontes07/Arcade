import * as React from "react";
import { Badge, Button, Card, Text, makeStyles, tokens } from "@fluentui/react-components";
import { PromptRecord } from "../../models/prompt";
import { getAppCatalogEntry } from "../../data/appCatalog";
import { getAppIcon } from "../../ui/appIcons";

const useStyles = makeStyles({
  card: {
    display: "grid",
    gap: "12px",
    padding: "16px",
    backgroundColor: tokens.colorNeutralBackground1,
    borderRadius: "12px",
    boxShadow: "0 6px 18px rgba(12, 18, 26, 0.08)",
    transition: "transform 0.12s ease, box-shadow 0.12s ease",
    willChange: "transform",
    ":hover": {
      transform: "translateY(-4px)",
      boxShadow: "0 12px 24px rgba(12, 18, 26, 0.12)",
    },
  },
  header: {
    display: "flex",
    justifyContent: "space-between",
    gap: "16px",
    alignItems: "start",
    flexWrap: "wrap",
  },
  title: {
    margin: 0,
    fontSize: "18px",
    lineHeight: "24px",
  },
  titleRow: {
    display: "flex",
    alignItems: "center",
    gap: "10px",
    minWidth: 0,
  },
  meta: {
    color: tokens.colorNeutralForeground3,
  },
  tags: {
    display: "flex",
    gap: "8px",
    flexWrap: "wrap",
  },
  actions: {
    display: "flex",
    gap: "8px",
    flexWrap: "wrap",
  },
});

type Props = {
  prompt: PromptRecord;
  currentUserUpn: string;
  onCopy: (prompt: PromptRecord) => void | Promise<void>;
  onShare: (prompt: PromptRecord) => void | Promise<void>;
  onDetails: (prompt: PromptRecord) => void;
  onUpvote: (prompt: PromptRecord) => void;
};

function getPromptAuthorLabel(prompt: PromptRecord): string {
  const candidates = [prompt.author, prompt.createdByName, prompt.createdByUpn].map((value) =>
    typeof value === "string" ? value.trim() : ""
  );

  for (const candidate of candidates) {
    const key = candidate.toLowerCase();
    if (!candidate || key === "unknown" || key === "unknown@unknown") continue;
    return candidate;
  }

  return "Unknown";
}

export default function PromptCard(props: Props) {
  const styles = useStyles();
  const { prompt } = props;
  const appEntry = getAppCatalogEntry(prompt.app);
  const voters = Array.isArray(prompt.votersUpn)
    ? prompt.votersUpn
    : Array.isArray(prompt.votedByUpns)
      ? prompt.votedByUpns
      : [];
  const currentUpn = props.currentUserUpn.trim().toLowerCase();
  const alreadyVoted =
    !!currentUpn && voters.some((upn) => upn.trim().toLowerCase() === currentUpn);
  const authorLabel = getPromptAuthorLabel(prompt);

  return (
    <Card className={styles.card}>
      <div className={styles.header}>
        <div>
          <div className={styles.titleRow}>
            <span className="prompt-app-icon" aria-hidden="true">
              {getAppIcon(prompt.app)}
            </span>
            <h3 className={styles.title}>{prompt.title}</h3>
          </div>
          <Text size={200} className={styles.meta}>
            {appEntry.label} • {prompt.team} • by {authorLabel}
          </Text>
        </div>
        <Text size={200} className={styles.meta}>
          Usage: {prompt.usage} • Votes: {prompt.votes}
        </Text>
      </div>

      <Text>{prompt.text}</Text>

      <div className={styles.tags}>
        {prompt.tags.map((tag) => (
          <Badge key={tag} appearance="tint" color="brand">
            {tag}
          </Badge>
        ))}
      </div>

      <div className={styles.actions}>
        <Button
          appearance="secondary"
          className={alreadyVoted ? "prompt-vote-active" : undefined}
          onClick={() => props.onUpvote(prompt)}
        >
          {alreadyVoted ? "Upvoted" : "Upvote"}
        </Button>
        <Button appearance="secondary" onClick={() => props.onCopy(prompt)}>
          Copy
        </Button>
        <Button appearance="primary" onClick={() => props.onShare(prompt)}>
          Share
        </Button>
        <Button appearance="subtle" onClick={() => props.onDetails(prompt)}>
          Details
        </Button>
      </div>
    </Card>
  );
}
