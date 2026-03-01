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
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import { UseCaseRecord } from "../../models/useCase";

const useStyles = makeStyles({
  surface: {
    width: "min(1000px, calc(100vw - 24px))",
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
  copyActions: {
    display: "flex",
    gap: "8px",
    flexWrap: "wrap",
  },
  status: {
    marginTop: "4px",
  },
});

type Props = {
  open: boolean;
  useCase: UseCaseRecord | null;
  onOpenChange: (open: boolean) => void;
};

function resolveCreatedBy(useCase: UseCaseRecord): string {
  const createdByName = (useCase.createdByName || "").trim();
  if (createdByName) return createdByName;
  const createdByUpn = (useCase.createdByUpn || "").trim();
  if (createdByUpn) return createdByUpn;
  return "Unknown";
}

function formatCreatedAt(createdAt: string): string {
  const parsed = new Date(createdAt);
  if (Number.isNaN(parsed.getTime())) return "Unknown date";
  return parsed.toLocaleString();
}

async function copyToClipboard(value: string): Promise<boolean> {
  if (!navigator.clipboard) return false;
  try {
    await navigator.clipboard.writeText(value);
    return true;
  } catch {
    return false;
  }
}

export default function UseCaseDetailsDialog(props: Props) {
  const styles = useStyles();
  const { useCase } = props;
  const [status, setStatus] = React.useState<string | null>(null);
  const [statusIntent, setStatusIntent] = React.useState<"success" | "error">("success");

  React.useEffect(() => {
    if (!status) return;
    const timeoutId = window.setTimeout(() => setStatus(null), 2200);
    return () => window.clearTimeout(timeoutId);
  }, [status]);

  React.useEffect(() => {
    if (!props.open) {
      setStatus(null);
    }
  }, [props.open]);

  if (!useCase) return null;

  async function onCopyPrompt() {
    const copied = await copyToClipboard(useCase.promptActivity || "");
    setStatus(copied ? "Copied prompt/activity." : "Clipboard is unavailable in this context.");
    setStatusIntent(copied ? "success" : "error");
  }

  async function onCopySolution() {
    const copied = await copyToClipboard(useCase.solution || "");
    setStatus(copied ? "Copied solution." : "Clipboard is unavailable in this context.");
    setStatusIntent(copied ? "success" : "error");
  }

  return (
    <Dialog open={props.open} onOpenChange={(_, data) => props.onOpenChange(data.open)}>
      <DialogSurface className={styles.surface}>
        <DialogBody>
          <DialogTitle>{useCase.useCaseName}</DialogTitle>
          <DialogContent className={styles.content}>
            <Text size={200} className={styles.meta}>
              {useCase.function} • {useCase.category} • By {resolveCreatedBy(useCase)} • {formatCreatedAt(useCase.createdAt)}
            </Text>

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

            <div className={styles.copyActions}>
              <Button appearance="primary" onClick={onCopyPrompt}>
                Copy Prompt/Activity
              </Button>
              <Button appearance="secondary" onClick={onCopySolution}>
                Copy Solution
              </Button>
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
