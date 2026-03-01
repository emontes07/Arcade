import * as React from "react";
import { Button, Card, Text, makeStyles, tokens } from "@fluentui/react-components";
import { UseCaseRecord } from "../../models/useCase";

const useStyles = makeStyles({
  card: {
    display: "grid",
    gap: "10px",
    padding: "14px",
    borderRadius: "12px",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    boxShadow: "0 6px 18px rgba(12, 18, 26, 0.08)",
    backgroundColor: tokens.colorNeutralBackground1,
  },
  title: {
    fontWeight: 700,
    fontSize: "18px",
    lineHeight: "24px",
    margin: 0,
  },
  meta: {
    color: tokens.colorNeutralForeground3,
  },
  preview: {
    color: tokens.colorNeutralForeground2,
    display: "-webkit-box",
    WebkitLineClamp: 2,
    WebkitBoxOrient: "vertical",
    overflow: "hidden",
    textOverflow: "ellipsis",
    minHeight: "42px",
  },
  actions: {
    display: "flex",
    gap: "8px",
    marginTop: "2px",
  },
});

type Props = {
  useCase: UseCaseRecord;
  onDetails?: (useCase: UseCaseRecord) => void;
  onEdit?: (useCase: UseCaseRecord) => void;
  onDelete?: (useCase: UseCaseRecord) => void;
  onToggleVote?: (useCase: UseCaseRecord) => void;
  currentUserUpn?: string;
};

function getSubmittedBy(useCase: UseCaseRecord): string {
  const createdByName = (useCase.createdByName || "").trim();
  if (createdByName) return createdByName;
  const createdByUpn = (useCase.createdByUpn || "").trim();
  if (createdByUpn) return createdByUpn;
  return "Unknown";
}

export default function UseCaseCard(props: Props) {
  const styles = useStyles();
  const { useCase } = props;
  const submittedBy = getSubmittedBy(useCase);
  const normalizedCurrentUpn = (props.currentUserUpn || "").trim().toLowerCase();
  const voters = Array.isArray(useCase.votersUpn)
    ? useCase.votersUpn.map((value) => (value || "").trim().toLowerCase()).filter(Boolean)
    : [];
  const voteCount = typeof useCase.voteCount === "number" ? Math.max(0, useCase.voteCount) : voters.length;
  const alreadyVoted = normalizedCurrentUpn ? voters.includes(normalizedCurrentUpn) : false;

  return (
    <Card className={styles.card}>
      <h3 className={styles.title}>{useCase.useCaseName}</h3>
      <Text size={200} className={styles.meta}>
        {useCase.function} • {useCase.category}
      </Text>
      <Text size={200} className={styles.meta}>
        Submitted by {submittedBy} • Votes: {Math.max(voteCount, voters.length)}
      </Text>
      <Text size={300} className={styles.preview}>
        {useCase.challenge}
      </Text>
      <div className={styles.actions}>
        {props.onEdit && (
          <Button appearance="primary" onClick={() => props.onEdit?.(useCase)}>
            Edit
          </Button>
        )}
        {props.onDelete && (
          <Button appearance="secondary" onClick={() => props.onDelete?.(useCase)}>
            Delete
          </Button>
        )}
        {props.onToggleVote && (
          <Button appearance={alreadyVoted ? "secondary" : "primary"} onClick={() => props.onToggleVote?.(useCase)}>
            {alreadyVoted ? "Upvoted" : "Upvote"}
          </Button>
        )}
        {props.onDetails && (
          <Button appearance="secondary" onClick={() => props.onDetails?.(useCase)}>
            Details
          </Button>
        )}
      </div>
    </Card>
  );
}
