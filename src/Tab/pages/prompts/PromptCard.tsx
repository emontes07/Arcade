import * as React from "react";
import { Badge, Button, Card, Text, makeStyles, tokens } from "@fluentui/react-components";
import { PromptRecord } from "../../models/prompt";
import { getAppIcon } from "../../ui/appIcons";
import defaultPromptImage from "../../assets/prompt-default.png";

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
  headerMain: {
    display: "flex",
    alignItems: "flex-start",
    gap: "12px",
    minWidth: 0,
    flex: "1 1 520px",
  },
  coverThumb: {
    width: "52px",
    height: "52px",
    borderRadius: "10px",
    objectFit: "cover",
    flexShrink: 0,
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground3,
  },
  titleBlock: {
    minWidth: 0,
    flex: "1 1 auto",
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
  stats: {
    color: tokens.colorNeutralForeground3,
    flex: "0 0 auto",
    whiteSpace: "nowrap",
  },
  promptPreview: {
    maxHeight: "88px",
    overflow: "hidden",
  },
  promptPreviewText: {
    display: "-webkit-box",
    WebkitBoxOrient: "vertical",
    WebkitLineClamp: 4,
    overflow: "hidden",
    lineHeight: "22px",
    whiteSpace: "pre-wrap",
    overflowWrap: "anywhere",
    wordBreak: "break-word",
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
  defaultPromptImageUrl?: string;
  appIcons?: Record<string, string>;
  onCopy: (prompt: PromptRecord) => void | Promise<void>;
  onShare: (prompt: PromptRecord) => void | Promise<void>;
  onDetails: (prompt: PromptRecord) => void;
  onUpvote: (prompt: PromptRecord) => void;
  onToggleSave: (prompt: PromptRecord) => void;
  onEdit: (prompt: PromptRecord) => void;
  onDelete: (prompt: PromptRecord) => void | Promise<void>;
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

function getPromptImageSrc(prompt: PromptRecord, defaultPromptImageUrl?: string): string {
  const coverImageUrl = (prompt.coverImageUrl || "").trim();
  if (coverImageUrl) return coverImageUrl;
  return (defaultPromptImageUrl || "").trim() || defaultPromptImage;
}

function getPreviewText(text: string): string {
  return (text || "")
    .replace(/\r\n/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

function isPromptOwner(prompt: PromptRecord, currentUserUpn: string): boolean {
  const ownerUpn = (prompt.createdByUpn || "").trim().toLowerCase();
  const viewerUpn = (currentUserUpn || "").trim().toLowerCase();
  return !!ownerUpn && !!viewerUpn && ownerUpn === viewerUpn;
}

export default function PromptCard(props: Props) {
  const styles = useStyles();
  const { prompt } = props;
  const appLabel = (prompt.app || "").trim() || "General";
  const voters = Array.isArray(prompt.votersUpn)
    ? prompt.votersUpn
    : Array.isArray(prompt.votedByUpns)
      ? prompt.votedByUpns
      : [];
  const currentUpn = props.currentUserUpn.trim().toLowerCase();
  const alreadyVoted =
    !!currentUpn && voters.some((upn) => upn.trim().toLowerCase() === currentUpn);
  const savedBy = Array.isArray(prompt.savedByUpns) ? prompt.savedByUpns : [];
  const alreadySaved =
    !!currentUpn && savedBy.some((upn) => upn.trim().toLowerCase() === currentUpn);
  const authorLabel = getPromptAuthorLabel(prompt);
  const imageSrc = getPromptImageSrc(prompt, props.defaultPromptImageUrl);
  const canManage = isPromptOwner(prompt, props.currentUserUpn);
  const previewText = getPreviewText(prompt.text);

  return (
    <Card className={styles.card}>
      <div className={styles.header}>
        <div className={styles.headerMain}>
          <img
            src={imageSrc}
            alt={`${prompt.title} cover`}
            className={styles.coverThumb}
            loading="lazy"
            onError={(event) => {
              if (event.currentTarget.dataset.fallbackApplied) return;
              event.currentTarget.dataset.fallbackApplied = "true";
              event.currentTarget.src = defaultPromptImage;
            }}
          />
          <div className={styles.titleBlock}>
            <div className={styles.titleRow}>
              <span className="prompt-app-icon" aria-hidden="true">
                {getAppIcon(prompt.app, props.appIcons)}
              </span>
              <h3 className={styles.title}>{prompt.title}</h3>
              {prompt.isOfficial && (
                <Badge appearance="filled" color="success">
                  Official
                </Badge>
              )}
            </div>
            <Text size={200} className={styles.meta}>
              {appLabel} • {prompt.team} • by {authorLabel}
            </Text>
            {!!(prompt.agentName || "").trim() && (
              <Text size={200} className={styles.meta}>
                Agent: {prompt.agentName}
              </Text>
            )}
          </div>
        </div>
        <Text size={200} className={styles.stats}>
          Usage: {prompt.usage} • Votes: {prompt.votes}
        </Text>
      </div>

      <div className={styles.promptPreview}>
        <div className={styles.promptPreviewText} title={previewText}>
          {previewText}
        </div>
      </div>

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
        <Button appearance="secondary" onClick={() => props.onToggleSave(prompt)}>
          {alreadySaved ? "Bookmarked" : "Bookmark"}
        </Button>
        <Button appearance="primary" onClick={() => props.onShare(prompt)}>
          Share
        </Button>
        {!!(prompt.agentUrl || "").trim() && (
          <Button
            appearance="secondary"
            onClick={() => window.open(prompt.agentUrl, "_blank", "noopener,noreferrer")}
          >
            Open agent
          </Button>
        )}
        <Button appearance="subtle" onClick={() => props.onDetails(prompt)}>
          Details
        </Button>
        {canManage && (
          <Button appearance="secondary" onClick={() => props.onEdit(prompt)}>
            Edit
          </Button>
        )}
        {canManage && (
          <Button appearance="secondary" onClick={() => props.onDelete(prompt)}>
            Delete
          </Button>
        )}
      </div>
    </Card>
  );
}
