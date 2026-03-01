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
  Dropdown,
  Field,
  Input,
  MessageBar,
  MessageBarBody,
  Option,
  Text,
  Textarea,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import {
  BusinessImpact,
  Ease,
  TimeSaved,
  Technology,
  UseCaseCategory,
  UseCaseFunction,
  UseCaseRecord,
} from "../../models/useCase";
import { useCurrentUser } from "../../hooks/useCurrentUser";
import { updateUseCase } from "../../data/useCasesStore";

const FUNCTION_OPTIONS: UseCaseFunction[] = [
  "People Leader",
  "Sales",
  "Marketing",
  "Finance",
  "HR",
  "IT",
  "Operations",
  "Customer Service",
  "Other",
];

const CATEGORY_OPTIONS: UseCaseCategory[] = [
  "Personal Productivity",
  "Customer Experience",
  "Process Automation",
  "Knowledge Management",
  "Communication",
  "Reporting & Analytics",
  "Other",
];

const TECHNOLOGY_OPTIONS: Technology[] = [
  "Microsoft 365 Copilot",
  "Copilot in Teams",
  "Copilot in Outlook",
  "Copilot in Word",
  "Copilot in Excel",
  "Copilot in PowerPoint",
  "Copilot Studio",
  "Power Automate",
  "SharePoint",
  "Other",
];

const TIME_SAVED_OPTIONS: TimeSaved[] = ["< 1 hour", "1–2 hours", "3–5 hours", "6–10 hours", "10+ hours"];
const EASE_OPTIONS: Ease[] = ["Easy (no setup)", "Medium (some setup)", "Hard (technical / change mgmt)"];
const IMPACT_OPTIONS: BusinessImpact[] = ["Low", "Medium", "High", "Critical"];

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
  actions: {
    display: "flex",
    gap: "8px",
    flexWrap: "wrap",
  },
  status: {
    marginTop: "4px",
  },
  editGrid: {
    display: "grid",
    gridTemplateColumns: "repeat(2, minmax(200px, 1fr))",
    gap: "10px 12px",
    "@media (max-width: 760px)": {
      gridTemplateColumns: "1fr",
    },
  },
  fullWidth: {
    gridColumn: "1 / -1",
  },
});

type Props = {
  open: boolean;
  useCase: UseCaseRecord | null;
  onOpenChange: (open: boolean) => void;
};

type EditableDraft = {
  useCaseName: string;
  function: UseCaseFunction | "";
  category: UseCaseCategory | "";
  challenge: string;
  solution: string;
  promptActivity: string;
  technology: Technology | "";
  timeSavedPerWeek: TimeSaved | "";
  easeOfImplementation: Ease | "";
  businessImpact: BusinessImpact | "";
};

const EMPTY_DRAFT: EditableDraft = {
  useCaseName: "",
  function: "",
  category: "",
  challenge: "",
  solution: "",
  promptActivity: "",
  technology: "",
  timeSavedPerWeek: "",
  easeOfImplementation: "",
  businessImpact: "",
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

function normalizeUpn(value: string): string {
  return (value || "").trim().toLowerCase();
}

function toDraft(useCase: UseCaseRecord): EditableDraft {
  return {
    useCaseName: useCase.useCaseName || "",
    function: useCase.function || "",
    category: useCase.category || "",
    challenge: useCase.challenge || "",
    solution: useCase.solution || "",
    promptActivity: useCase.promptActivity || "",
    technology: useCase.technology || "",
    timeSavedPerWeek: useCase.timeSavedPerWeek || "",
    easeOfImplementation: useCase.easeOfImplementation || "",
    businessImpact: useCase.businessImpact || "",
  };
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
  const currentUser = useCurrentUser();
  const { useCase } = props;
  const [status, setStatus] = React.useState<string | null>(null);
  const [statusIntent, setStatusIntent] = React.useState<"success" | "error">("success");
  const [isEditing, setIsEditing] = React.useState(false);
  const [draft, setDraft] = React.useState<EditableDraft>(EMPTY_DRAFT);

  React.useEffect(() => {
    if (!status) return;
    const timeoutId = window.setTimeout(() => setStatus(null), 2200);
    return () => window.clearTimeout(timeoutId);
  }, [status]);

  React.useEffect(() => {
    if (!props.open || !useCase) {
      setStatus(null);
      setIsEditing(false);
      setDraft(EMPTY_DRAFT);
      return;
    }
    setStatus(null);
    setIsEditing(false);
    setDraft(toDraft(useCase));
  }, [props.open, useCase]);

  if (!useCase) return null;

  const isOwner = normalizeUpn(useCase.createdByUpn) === normalizeUpn(currentUser.upn);

  function setField<K extends keyof EditableDraft>(key: K, value: EditableDraft[K]) {
    setDraft((current) => ({ ...current, [key]: value }));
  }

  async function onCopyPrompt() {
    const copied = await copyToClipboard(useCase.promptActivity || "");
    setStatus(copied ? "Copied prompt/activity." : "Clipboard is unavailable in this context.");
    setStatusIntent(copied ? "success" : "error");
  }

  function validateDraft(): string | null {
    if (!draft.useCaseName.trim()) return "Use Case Name is required.";
    if (!draft.function) return "Function is required.";
    if (!draft.category) return "Category is required.";
    if (!draft.challenge.trim()) return "Challenge is required.";
    if (!draft.solution.trim()) return "Solution is required.";
    if (!draft.promptActivity.trim()) return "Prompt / Activity is required.";
    return null;
  }

  function startEdit() {
    if (!isOwner) return;
    setDraft(toDraft(useCase));
    setIsEditing(true);
  }

  function cancelEdit() {
    setDraft(toDraft(useCase));
    setIsEditing(false);
    setStatus(null);
  }

  function saveEdit() {
    if (!isOwner) return;
    const validationError = validateDraft();
    if (validationError) {
      setStatus(validationError);
      setStatusIntent("error");
      return;
    }

    const updated = updateUseCase(useCase.id, {
      useCaseName: draft.useCaseName.trim(),
      function: draft.function as UseCaseFunction,
      category: draft.category as UseCaseCategory,
      challenge: draft.challenge.trim(),
      solution: draft.solution.trim(),
      promptActivity: draft.promptActivity.trim(),
      technology: draft.technology || undefined,
      timeSavedPerWeek: draft.timeSavedPerWeek || undefined,
      easeOfImplementation: draft.easeOfImplementation || undefined,
      businessImpact: draft.businessImpact || undefined,
    });

    if (!updated) {
      setStatus("Could not save changes right now.");
      setStatusIntent("error");
      return;
    }

    setIsEditing(false);
    setStatus("Use case updated.");
    setStatusIntent("success");
  }

  return (
    <Dialog open={props.open} onOpenChange={(_, data) => props.onOpenChange(data.open)}>
      <DialogSurface className={styles.surface}>
        <DialogBody>
          <DialogTitle>{isEditing ? "Edit Use Case" : useCase.useCaseName}</DialogTitle>
          <DialogContent className={styles.content}>
            <Text size={200} className={styles.meta}>
              {useCase.function} • {useCase.category} • Submitted by {resolveCreatedBy(useCase)} • {formatCreatedAt(useCase.createdAt)}
            </Text>

            {!isEditing ? (
              <>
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
              </>
            ) : (
              <div className={styles.editGrid}>
                <Field label="Use Case Name" required className={styles.fullWidth}>
                  <Input value={draft.useCaseName} onChange={(_, data) => setField("useCaseName", data.value)} />
                </Field>

                <Field label="Function" required>
                  <Dropdown
                    selectedOptions={draft.function ? [draft.function] : []}
                    value={draft.function || ""}
                    placeholder="Select function"
                    onOptionSelect={(_, data) => setField("function", (data.optionValue ?? "") as UseCaseFunction | "")}
                  >
                    {FUNCTION_OPTIONS.map((option) => (
                      <Option key={option} value={option}>
                        {option}
                      </Option>
                    ))}
                  </Dropdown>
                </Field>

                <Field label="Category" required>
                  <Dropdown
                    selectedOptions={draft.category ? [draft.category] : []}
                    value={draft.category || ""}
                    placeholder="Select category"
                    onOptionSelect={(_, data) => setField("category", (data.optionValue ?? "") as UseCaseCategory | "")}
                  >
                    {CATEGORY_OPTIONS.map((option) => (
                      <Option key={option} value={option}>
                        {option}
                      </Option>
                    ))}
                  </Dropdown>
                </Field>

                <Field label="Challenge" required className={styles.fullWidth}>
                  <Textarea
                    value={draft.challenge}
                    resize="vertical"
                    onChange={(_, data) => setField("challenge", data.value)}
                  />
                </Field>

                <Field label="Solution" required className={styles.fullWidth}>
                  <Textarea
                    value={draft.solution}
                    resize="vertical"
                    onChange={(_, data) => setField("solution", data.value)}
                  />
                </Field>

                <Field label="Prompt / Activity" required className={styles.fullWidth}>
                  <Textarea
                    value={draft.promptActivity}
                    resize="vertical"
                    onChange={(_, data) => setField("promptActivity", data.value)}
                  />
                </Field>

                <Field label="Technology">
                  <Dropdown
                    selectedOptions={draft.technology ? [draft.technology] : []}
                    value={draft.technology || ""}
                    placeholder="Optional"
                    onOptionSelect={(_, data) => setField("technology", (data.optionValue ?? "") as Technology | "")}
                  >
                    {TECHNOLOGY_OPTIONS.map((option) => (
                      <Option key={option} value={option}>
                        {option}
                      </Option>
                    ))}
                  </Dropdown>
                </Field>

                <Field label="Time saved per week">
                  <Dropdown
                    selectedOptions={draft.timeSavedPerWeek ? [draft.timeSavedPerWeek] : []}
                    value={draft.timeSavedPerWeek || ""}
                    placeholder="Optional"
                    onOptionSelect={(_, data) =>
                      setField("timeSavedPerWeek", (data.optionValue ?? "") as TimeSaved | "")
                    }
                  >
                    {TIME_SAVED_OPTIONS.map((option) => (
                      <Option key={option} value={option}>
                        {option}
                      </Option>
                    ))}
                  </Dropdown>
                </Field>

                <Field label="Ease of implementation">
                  <Dropdown
                    selectedOptions={draft.easeOfImplementation ? [draft.easeOfImplementation] : []}
                    value={draft.easeOfImplementation || ""}
                    placeholder="Optional"
                    onOptionSelect={(_, data) =>
                      setField("easeOfImplementation", (data.optionValue ?? "") as Ease | "")
                    }
                  >
                    {EASE_OPTIONS.map((option) => (
                      <Option key={option} value={option}>
                        {option}
                      </Option>
                    ))}
                  </Dropdown>
                </Field>

                <Field label="Business impact">
                  <Dropdown
                    selectedOptions={draft.businessImpact ? [draft.businessImpact] : []}
                    value={draft.businessImpact || ""}
                    placeholder="Optional"
                    onOptionSelect={(_, data) =>
                      setField("businessImpact", (data.optionValue ?? "") as BusinessImpact | "")
                    }
                  >
                    {IMPACT_OPTIONS.map((option) => (
                      <Option key={option} value={option}>
                        {option}
                      </Option>
                    ))}
                  </Dropdown>
                </Field>
              </div>
            )}

            <div className={styles.actions}>
              {isEditing ? (
                <>
                  <Button appearance="primary" onClick={saveEdit}>
                    Save
                  </Button>
                  <Button appearance="secondary" onClick={cancelEdit}>
                    Cancel
                  </Button>
                </>
              ) : isOwner ? (
                <Button appearance="primary" onClick={startEdit}>
                  Edit
                </Button>
              ) : (
                <Button appearance="secondary" onClick={onCopyPrompt}>
                  Copy Prompt/Activity
                </Button>
              )}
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
