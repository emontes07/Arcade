import * as React from "react";
import { Badge, Button, Card, Text, makeStyles, tokens } from "@fluentui/react-components";
import { PromptRecord } from "../../models/prompt";

const useStyles = makeStyles({
  card: {
    display: "grid",
    gap: "12px",
    padding: "16px",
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
  onCopy: (prompt: PromptRecord) => void;
  onRun: (prompt: PromptRecord) => void;
  onDetails: (prompt: PromptRecord) => void;
};

export default function PromptCard(props: Props) {
  const styles = useStyles();
  const { prompt } = props;

  return (
    <Card className={styles.card}>
      <div className={styles.header}>
        <div>
          <h3 className={styles.title}>{prompt.title}</h3>
          <Text size={200} className={styles.meta}>
            {prompt.app} • {prompt.team} • by {prompt.author}
          </Text>
        </div>
        <Text size={200} className={styles.meta}>
          Usage: {prompt.usage}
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
        <Button appearance="secondary" onClick={() => props.onCopy(prompt)}>
          Copy
        </Button>
        <Button appearance="primary" onClick={() => props.onRun(prompt)}>
          Run
        </Button>
        <Button appearance="subtle" onClick={() => props.onDetails(prompt)}>
          Details
        </Button>
      </div>
    </Card>
  );
}
