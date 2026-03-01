import * as React from "react";
import { Body1, Button, Card, Text, Title1, makeStyles } from "@fluentui/react-components";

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
  sections: {
    display: "grid",
    gap: "12px",
  },
  section: {
    padding: "14px",
    display: "grid",
    gap: "8px",
  },
  list: {
    margin: 0,
    paddingLeft: "18px",
    display: "grid",
    gap: "6px",
  },
});

export default function UnderstandingUseCasesPage(props: { onBack: () => void }) {
  const styles = useStyles();

  return (
    <div className={styles.root}>
      <div className={styles.header}>
        <div className={styles.headerText}>
          <Title1 style={{ margin: 0 }}>
            Understanding Use Cases
          </Title1>
          <Body1 style={{ margin: 0 }}>
            Guidance for writing useful, reusable Copilot stories your peers can trust.
          </Body1>
        </div>
        <Button appearance="secondary" onClick={props.onBack}>
          Back
        </Button>
      </div>

      <div className={styles.sections}>
        <Card className={styles.section}>
          <Text size={400} weight="semibold">
            What makes a great use case
          </Text>
          <ul className={styles.list}>
            <li>Problem: explain the situation and friction in plain language.</li>
            <li>Solution: describe what changed and why the approach worked.</li>
            <li>Prompt/Activity: include the exact prompt, workflow, or repeatable steps.</li>
            <li>Impact: quantify saved time, quality improvements, or risk reduction.</li>
          </ul>
        </Card>

        <Card className={styles.section}>
          <Text size={400} weight="semibold">
            How to avoid duplicates
          </Text>
          <ul className={styles.list}>
            <li>Search by use case name, function, and category before submitting.</li>
            <li>Check challenge wording and prompt text for similar patterns.</li>
            <li>If similar exists, extend it with additional notes instead of creating a near-copy.</li>
          </ul>
        </Card>

        <Card className={styles.section}>
          <Text size={400} weight="semibold">
            What&apos;s coming
          </Text>
          <ul className={styles.list}>
            <li>An assistant to suggest likely duplicates during submission.</li>
            <li>Smarter search and auto-summarized themes from past submissions.</li>
            <li>Guided recommendations on prompt quality and measurable impact.</li>
          </ul>
        </Card>
      </div>
    </div>
  );
}
