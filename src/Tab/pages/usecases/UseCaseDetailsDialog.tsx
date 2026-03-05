import * as React from "react";
import {
  Button,
  Dialog,
  DialogActions,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
  DialogTrigger,
  MessageBar,
  MessageBarBody,
  Text,
  Textarea,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import { UseCaseCommentRecord, UseCaseRecord } from "../../models/useCase";

const useStyles = makeStyles({
  surface: {
    width: "min(1320px, calc(100vw - 24px))",
    maxWidth: "none",
  },
  content: {
    display: "grid",
    gap: "14px",
  },
  meta: {
    color: tokens.colorNeutralForeground3,
  },
  section: {
    display: "grid",
    gap: "6px",
    padding: "10px",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    borderRadius: "10px",
    backgroundColor: tokens.colorNeutralBackground2,
  },
  sectionTitle: {
    fontWeight: 600,
  },
  sectionBody: {
    whiteSpace: "pre-wrap",
    overflowWrap: "anywhere",
    wordBreak: "break-word",
  },
  chips: {
    display: "flex",
    gap: "8px",
    flexWrap: "wrap",
  },
  chip: {
    display: "inline-flex",
    alignItems: "center",
    padding: "2px 10px",
    borderRadius: "999px",
    backgroundColor: tokens.colorNeutralBackground3,
    color: tokens.colorNeutralForeground2,
    border: `1px solid ${tokens.colorNeutralStroke2}`,
  },
  actions: {
    display: "flex",
    gap: "8px",
    flexWrap: "wrap",
  },
  status: {
    marginTop: "4px",
  },
  commentsList: {
    display: "grid",
    gap: "8px",
    maxHeight: "220px",
    overflowY: "auto",
    paddingRight: "2px",
  },
  commentItem: {
    display: "grid",
    gap: "4px",
    padding: "8px",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    borderRadius: "8px",
    backgroundColor: tokens.colorNeutralBackground1,
  },
  commentMeta: {
    color: tokens.colorNeutralForeground3,
    fontSize: "12px",
  },
  composer: {
    display: "grid",
    gap: "8px",
    marginTop: "6px",
  },
  commentsError: {
    marginTop: "6px",
  },
});

type Props = {
  open: boolean;
  useCase: UseCaseRecord | null;
  onOpenChange: (open: boolean) => void;
  onEditRequest?: (useCase: UseCaseRecord) => void;
  onToggleVote?: (useCase: UseCaseRecord) => void | Promise<void>;
  currentUserUpn?: string;
  currentUserName?: string;
};

function getSubmittedBy(useCase: UseCaseRecord): string {
  const createdByName = (useCase.createdByName || "").trim();
  if (createdByName) return createdByName;
  const createdByUpn = (useCase.createdByUpn || "").trim();
  if (createdByUpn) return createdByUpn;
  return "Unknown";
}

function formatDateTime(value: string): string {
  const parsed = new Date(value);
  if (Number.isNaN(parsed.getTime())) return "Unknown date";
  return parsed.toLocaleString();
}

function toText(value: unknown): string {
  return typeof value === "string" ? value.trim() : "";
}

export default function UseCaseDetailsDialog(props: Props) {
  const styles = useStyles();
  const { useCase } = props;
  const [status, setStatus] = React.useState<string | null>(null);
  const [statusIntent, setStatusIntent] = React.useState<"success" | "error">("success");
  const [comments, setComments] = React.useState<UseCaseCommentRecord[]>([]);
  const [commentsLoading, setCommentsLoading] = React.useState(false);
  const [commentsError, setCommentsError] = React.useState<string | null>(null);
  const [commentText, setCommentText] = React.useState("");
  const [postingComment, setPostingComment] = React.useState(false);

  React.useEffect(() => {
    if (!status) return;
    const timeoutId = window.setTimeout(() => setStatus(null), 2200);
    return () => window.clearTimeout(timeoutId);
  }, [status]);

  React.useEffect(() => {
    if (!props.open) {
      setStatus(null);
      setCommentText("");
      setCommentsError(null);
    }
  }, [props.open]);

  React.useEffect(() => {
    let cancelled = false;

    async function loadComments() {
      if (!props.open || !useCase) return;
      setCommentsLoading(true);
      setCommentsError(null);

      try {
        const response = await fetch(`/api/usecases/${encodeURIComponent(useCase.id)}/comments`);
        const payload = (await response.json().catch(() => null)) as { error?: string } | UseCaseCommentRecord[] | null;

        if (!response.ok) {
          const message = payload && typeof payload === "object" && !Array.isArray(payload) ? payload.error : "";
          throw new Error(toText(message) || "Could not load comments.");
        }

        const items = Array.isArray(payload) ? payload : [];
        if (!cancelled) {
          setComments(items);
        }
      } catch (error) {
        if (cancelled) return;
        const message = error instanceof Error ? error.message : "Could not load comments.";
        setCommentsError(message);
      } finally {
        if (!cancelled) {
          setCommentsLoading(false);
        }
      }
    }

    loadComments();
    return () => {
      cancelled = true;
    };
  }, [props.open, useCase]);

  if (!useCase) return null;

  const normalizedCurrentUpn = (props.currentUserUpn || "").trim().toLowerCase();
  const voters = Array.isArray(useCase.votersUpn)
    ? useCase.votersUpn.map((value) => (value || "").trim().toLowerCase()).filter(Boolean)
    : [];
  const alreadyVoted = normalizedCurrentUpn ? voters.includes(normalizedCurrentUpn) : false;

  async function onToggleVoteClick() {
    if (!props.onToggleVote) return;
    await props.onToggleVote(useCase);
    setStatus(alreadyVoted ? "Vote removed." : "Upvoted.");
    setStatusIntent("success");
  }

  async function onPostCommentClick() {
    const trimmed = commentText.trim();
    if (!trimmed || postingComment) return;

    setPostingComment(true);
    setCommentsError(null);

    try {
      const createdByUpn = toText(props.currentUserUpn) || "unknown@unknown";
      const createdByName = toText(props.currentUserName) || createdByUpn || "Unknown";

      const response = await fetch(`/api/usecases/${encodeURIComponent(useCase.id)}/comments`, {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
        },
        body: JSON.stringify({
          commentText: trimmed,
          createdByUpn,
          createdByName,
        }),
      });

      const payload = (await response.json().catch(() => null)) as
        | { error?: string }
        | UseCaseCommentRecord
        | null;

      if (!response.ok || !payload || Array.isArray(payload)) {
        const message = payload && typeof payload === "object" && !Array.isArray(payload) ? payload.error : "";
        throw new Error(toText(message) || "Could not post comment.");
      }

      setComments((current) => [payload, ...current].sort((a, b) => b.createdAt.localeCompare(a.createdAt)));
      setCommentText("");
      setStatus("Comment posted.");
      setStatusIntent("success");
    } catch (error) {
      const message = error instanceof Error ? error.message : "Could not post comment.";
      setCommentsError(message);
      setStatus("Could not post comment.");
      setStatusIntent("error");
    } finally {
      setPostingComment(false);
    }
  }

  return (
    <Dialog open={props.open} onOpenChange={(_, data) => props.onOpenChange(data.open)}>
      <DialogSurface className={styles.surface}>
        <DialogBody>
          <DialogTitle>{useCase.useCaseName}</DialogTitle>
          <DialogContent className={styles.content}>
            <Text size={200} className={styles.meta}>
              {useCase.function} • {useCase.category} • Submitted by {getSubmittedBy(useCase)} • {formatDateTime(useCase.createdAt)}
            </Text>
            <Text size={200} className={styles.meta}>Votes: {Math.max(useCase.voteCount || 0, voters.length)}</Text>

            <div className={styles.section}>
              <Text size={300} className={styles.sectionTitle}>
                Challenge
              </Text>
              <Text className={styles.sectionBody}>{useCase.challenge}</Text>
            </div>

            <div className={styles.section}>
              <Text size={300} className={styles.sectionTitle}>
                Solution
              </Text>
              <Text className={styles.sectionBody}>{useCase.solution}</Text>
            </div>

            <div className={styles.section}>
              <Text size={300} className={styles.sectionTitle}>
                Prompt / Activity
              </Text>
              <Text className={styles.sectionBody}>{useCase.promptActivity}</Text>
            </div>

            <div className={styles.section}>
              <Text size={300} className={styles.sectionTitle}>
                Additional context
              </Text>
              <div className={styles.chips}>
                {useCase.technology && <span className={styles.chip}>Tech: {useCase.technology}</span>}
                {useCase.timeSavedPerWeek && <span className={styles.chip}>Time saved: {useCase.timeSavedPerWeek}</span>}
                {useCase.easeOfImplementation && <span className={styles.chip}>Ease: {useCase.easeOfImplementation}</span>}
                {useCase.businessImpact && <span className={styles.chip}>Impact: {useCase.businessImpact}</span>}
                {!useCase.technology &&
                  !useCase.timeSavedPerWeek &&
                  !useCase.easeOfImplementation &&
                  !useCase.businessImpact && <Text size={200}>No additional context provided.</Text>}
              </div>
            </div>

            <div className={styles.section}>
              <Text size={300} className={styles.sectionTitle}>
                Comments
              </Text>
              {commentsLoading ? (
                <Text size={200}>Loading comments...</Text>
              ) : comments.length === 0 ? (
                <Text size={200}>No comments yet.</Text>
              ) : (
                <div className={styles.commentsList}>
                  {comments.map((comment) => (
                    <div key={comment.id} className={styles.commentItem}>
                      <Text className={styles.commentMeta}>
                        {toText(comment.createdByName) || toText(comment.createdByUpn) || "Unknown"} • {formatDateTime(comment.createdAt)}
                      </Text>
                      <Text className={styles.sectionBody}>{comment.commentText}</Text>
                    </div>
                  ))}
                </div>
              )}

              <div className={styles.composer}>
                <Textarea
                  value={commentText}
                  onChange={(_, data) => setCommentText(data.value)}
                  placeholder="Add a comment"
                  resize="vertical"
                />
                <Button
                  appearance="primary"
                  onClick={onPostCommentClick}
                  disabled={!commentText.trim() || postingComment}
                >
                  {postingComment ? "Posting..." : "Post"}
                </Button>
              </div>
              {commentsError && (
                <div className={styles.commentsError}>
                  <MessageBar intent="error">
                    <MessageBarBody>{commentsError}</MessageBarBody>
                  </MessageBar>
                </div>
              )}
            </div>

            <div className={styles.actions}>
              {props.onEditRequest ? (
                <Button appearance="primary" onClick={() => props.onEditRequest?.(useCase)}>
                  Edit
                </Button>
              ) : props.onToggleVote ? (
                <Button appearance={alreadyVoted ? "secondary" : "primary"} onClick={onToggleVoteClick}>
                  {alreadyVoted ? "Upvoted" : "Upvote"}
                </Button>
              ) : null
              }
            </div>

            {status && (
              <div className={styles.status}>
                <MessageBar intent={statusIntent}>
                  <MessageBarBody>{status}</MessageBarBody>
                </MessageBar>
              </div>
            )}
          </DialogContent>

          <DialogActions>
            <DialogTrigger disableButtonEnhancement>
              <Button appearance="secondary">Close</Button>
            </DialogTrigger>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}
