import * as React from "react";
import {
  Body1,
  Button,
  Card,
  CardFooter,
  CardHeader,
  Divider,
  Field,
  Input,
  MessageBar,
  MessageBarBody,
  Text,
  Textarea,
  Title1,
  makeStyles,
} from "@fluentui/react-components";
import { addAgent } from "../data/agentsStore";
import { useCurrentUser } from "../hooks/useCurrentUser";
import { AgentAttachmentRecord, AgentImageRecord, AgentRecord } from "../models/agent";

type RequiredFieldKey = "name" | "short" | "author" | "agentUrl";

type PendingAttachment = {
  id: string;
  name: string;
  contentType: string;
  size: number;
  url: string;
};

type FormState = {
  name: string;
  short: string;
  author: string;
  agentUrl: string;
  tagsText: string;
  requirementsText: string;
  promptsText: string;
  screenshotsText: string;
  attachments: PendingAttachment[];
};

const useStyles = makeStyles({
  wrap: { display: "grid", gap: "16px" },
  formGrid: {
    display: "grid",
    gridTemplateColumns: "1fr 1fr",
    gap: "12px 16px",
  },
  full: { gridColumn: "1 / -1" },
  attachments: {
    display: "grid",
    gap: "8px",
  },
  attachmentsInput: {
    display: "none",
  },
  attachmentsList: {
    listStyle: "none",
    margin: 0,
    padding: 0,
    display: "grid",
    gap: "6px",
  },
  attachmentItem: {
    display: "flex",
    alignItems: "center",
    justifyContent: "space-between",
    gap: "10px",
    padding: "8px 10px",
    borderRadius: "8px",
    border: "1px solid rgba(0, 0, 0, 0.08)",
    backgroundColor: "#f8fafc",
  },
  attachmentMeta: {
    display: "grid",
    gap: "2px",
    minWidth: 0,
  },
  status: {
    width: "min(420px, calc(100vw - 28px))",
  },
});

function uid() {
  return crypto?.randomUUID?.() ?? `${Date.now()}-${Math.random()}`;
}

function splitLines(value: string): string[] {
  return value
    .split(/\r?\n/)
    .map((item) => item.trim())
    .filter(Boolean);
}

function splitCommaValues(value: string): string[] {
  const seen = new Set<string>();
  const tags: string[] = [];

  for (const raw of value.split(",")) {
    const tag = raw.trim();
    const key = tag.toLowerCase();
    if (!tag || seen.has(key)) continue;
    seen.add(key);
    tags.push(tag);
  }

  return tags;
}

function isHttpsUrl(value: string): boolean {
  try {
    const parsed = new URL(value);
    return parsed.protocol === "https:";
  } catch {
    return false;
  }
}

function formatBytes(size: number): string {
  if (!Number.isFinite(size) || size < 0) return "0 B";
  if (size < 1024) return `${size} B`;
  if (size < 1024 * 1024) return `${(size / 1024).toFixed(1)} KB`;
  return `${(size / (1024 * 1024)).toFixed(1)} MB`;
}

function isAllowedAttachment(file: File): boolean {
  const lowerName = file.name.toLowerCase();
  return (
    lowerName.endsWith(".png") ||
    lowerName.endsWith(".jpg") ||
    lowerName.endsWith(".jpeg") ||
    lowerName.endsWith(".pdf")
  );
}

function defaultAuthorFromUser(name: string): string {
  const normalized = (name || "").trim();
  if (!normalized || normalized.toLowerCase() === "unknown") return "";
  return normalized;
}

const EMPTY_FORM: FormState = {
  name: "",
  short: "",
  author: "",
  agentUrl: "",
  tagsText: "",
  requirementsText: "",
  promptsText: "",
  screenshotsText: "",
  attachments: [],
};

export default function SubmitAgentPage() {
  const styles = useStyles();
  const currentUser = useCurrentUser();
  const fileInputRef = React.useRef<HTMLInputElement>(null);

  const [form, setForm] = React.useState<FormState>(EMPTY_FORM);
  const [showErrors, setShowErrors] = React.useState(false);
  const [touched, setTouched] = React.useState<Record<RequiredFieldKey, boolean>>({
    name: false,
    short: false,
    author: false,
    agentUrl: false,
  });
  const [statusMessage, setStatusMessage] = React.useState<string | null>(null);
  const [statusIntent, setStatusIntent] = React.useState<"success" | "error">("success");

  React.useEffect(() => {
    if (!statusMessage) return;
    const timeoutId = window.setTimeout(() => setStatusMessage(null), 2600);
    return () => window.clearTimeout(timeoutId);
  }, [statusMessage]);

  React.useEffect(() => {
    const defaultAuthor = defaultAuthorFromUser(currentUser.name);
    if (!defaultAuthor) return;

    setForm((current) => {
      if (current.author.trim()) return current;
      return { ...current, author: defaultAuthor };
    });
  }, [currentUser.name]);

  function setField<K extends keyof FormState>(key: K, value: FormState[K]) {
    setForm((current) => ({ ...current, [key]: value }));
  }

  function touch(field: RequiredFieldKey) {
    setTouched((current) => ({ ...current, [field]: true }));
  }

  function shouldShow(field: RequiredFieldKey): boolean {
    return showErrors || touched[field];
  }

  function onSelectAttachments(event: React.ChangeEvent<HTMLInputElement>) {
    const files = Array.from(event.target.files ?? []);
    event.target.value = "";
    if (files.length === 0) return;

    const next = files
      .filter(isAllowedAttachment)
      .map((file) => ({
        id: uid(),
        name: file.name,
        contentType: file.type || "application/octet-stream",
        size: file.size,
        url: URL.createObjectURL(file),
      }));

    if (next.length === 0) {
      setStatusMessage("Only .png, .jpg, .jpeg, and .pdf files are supported.");
      setStatusIntent("error");
      return;
    }

    setField("attachments", [...form.attachments, ...next]);
  }

  function removeAttachmentAt(index: number) {
    setField(
      "attachments",
      form.attachments.filter((_, current) => current !== index)
    );
  }

  const errors = {
    name: !form.name.trim() ? "Agent Name is required" : "",
    short: !form.short.trim() ? "Short Description is required" : "",
    author: !form.author.trim() ? "Owner/Author is required" : "",
    agentUrl: !form.agentUrl.trim()
      ? "Agent URL is required"
      : !isHttpsUrl(form.agentUrl.trim())
        ? "Agent URL must be a valid https URL"
        : "",
  };

  const hasErrors = Object.values(errors).some(Boolean);

  function resetForm() {
    setForm({
      ...EMPTY_FORM,
      author: defaultAuthorFromUser(currentUser.name),
    });
    setShowErrors(false);
    setTouched({ name: false, short: false, author: false, agentUrl: false });
  }

  function submitAgent() {
    setShowErrors(true);
    if (hasErrors) {
      setStatusMessage("Please fix validation errors and try again.");
      setStatusIntent("error");
      return;
    }

    const now = new Date().toISOString();
    const tags = splitCommaValues(form.tagsText);
    const requirements = splitLines(form.requirementsText);
    const prompts = splitLines(form.promptsText);
    const screenshots = splitLines(form.screenshotsText);

    const attachments: AgentAttachmentRecord[] = form.attachments.map((file) => ({
      name: file.name,
      contentType: file.contentType,
      url: file.url,
    }));

    const images: AgentImageRecord[] = form.attachments
      .filter((item) => (item.contentType || "").toLowerCase().startsWith("image/"))
      .map((item) => ({
        id: item.id,
        fileName: item.name,
        contentType: item.contentType,
        size: item.size,
        uploadedAt: now,
      }));

    const record: AgentRecord = {
      id: uid(),
      name: form.name.trim(),
      short: form.short.trim(),
      author: form.author.trim(),
      agentUrl: form.agentUrl.trim(),
      screenshots,
      prompts,
      requirements,
      tags,
      images,
      attachments,
      source: "community",
      createdByUpn: currentUser.upn,
      createdByName: currentUser.name,
      createdAt: now,
      updatedAt: now,
    };

    addAgent(record);
    resetForm();
    setStatusMessage("Agent submitted.");
    setStatusIntent("success");
  }

  return (
    <div className={styles.wrap}>
      <div style={{ display: "grid", gap: 6 }}>
        <Title1 style={{ display: "block", marginBottom: 6 }}>Submit Agent</Title1>
        <Body1 style={{ display: "block", marginBottom: 0 }}>
          Submit a new agent so others can discover and reuse it.
        </Body1>
      </div>

      <Card>
        <CardHeader />
        <Divider />

        <div style={{ padding: 16 }}>
          <div className={styles.formGrid}>
            <Field
              label="Agent Name"
              required
              validationMessage={shouldShow("name") ? errors.name : ""}
            >
              <Input
                value={form.name}
                onChange={(_, data) => {
                  setField("name", data.value);
                  touch("name");
                }}
                onBlur={() => touch("name")}
                placeholder="Enter agent name"
              />
            </Field>

            <Field
              label="Owner/Author"
              required
              validationMessage={shouldShow("author") ? errors.author : ""}
            >
              <Input
                value={form.author}
                onChange={(_, data) => {
                  setField("author", data.value);
                  touch("author");
                }}
                onBlur={() => touch("author")}
                placeholder="Enter owner/author"
              />
            </Field>

            <Field
              className={styles.full}
              label="Short Description"
              required
              validationMessage={shouldShow("short") ? errors.short : ""}
            >
              <Textarea
                value={form.short}
                onChange={(_, data) => {
                  setField("short", data.value);
                  touch("short");
                }}
                onBlur={() => touch("short")}
                resize="vertical"
                placeholder="Describe what this agent does"
              />
            </Field>

            <Field
              className={styles.full}
              label="Agent URL"
              required
              validationMessage={shouldShow("agentUrl") ? errors.agentUrl : ""}
            >
              <Input
                value={form.agentUrl}
                onChange={(_, data) => {
                  setField("agentUrl", data.value);
                  touch("agentUrl");
                }}
                onBlur={() => touch("agentUrl")}
                placeholder="https://..."
              />
            </Field>

            <Field className={styles.full} label="Tags (comma-separated)">
              <Input
                value={form.tagsText}
                onChange={(_, data) => setField("tagsText", data.value)}
                placeholder="sales, automation, support"
              />
            </Field>

            <Field className={styles.full} label="Requirements (one per line)">
              <Textarea
                value={form.requirementsText}
                onChange={(_, data) => setField("requirementsText", data.value)}
                resize="vertical"
                placeholder="ServiceNow integration&#10;VPN logs access"
              />
            </Field>

            <Field className={styles.full} label="Sample prompts (one per line)">
              <Textarea
                value={form.promptsText}
                onChange={(_, data) => setField("promptsText", data.value)}
                resize="vertical"
                placeholder="How can I reset my VPN?&#10;Create an onboarding checklist"
              />
            </Field>

            <Field className={styles.full} label="Screenshots (image URLs, one per line)">
              <Textarea
                value={form.screenshotsText}
                onChange={(_, data) => setField("screenshotsText", data.value)}
                resize="vertical"
                placeholder="https://.../screenshot-1.jpg&#10;https://.../screenshot-2.jpg"
              />
            </Field>

            <Field className={styles.full} label="Attachments (images/PDF)">
              <div className={styles.attachments}>
                <input
                  ref={fileInputRef}
                  type="file"
                  accept=".png,.jpg,.jpeg,.pdf"
                  multiple
                  className={styles.attachmentsInput}
                  onChange={onSelectAttachments}
                />

                <Button appearance="secondary" onClick={() => fileInputRef.current?.click()}>
                  Add files
                </Button>

                {form.attachments.length === 0 ? (
                  <Text size={200}>No attachments selected.</Text>
                ) : (
                  <ul className={styles.attachmentsList}>
                    {form.attachments.map((file, index) => (
                      <li key={`${file.id}-${index}`} className={styles.attachmentItem}>
                        <div className={styles.attachmentMeta}>
                          <Text block weight="semibold">
                            {file.name}
                          </Text>
                          <Text size={100}>{formatBytes(file.size)}</Text>
                        </div>
                        <Button appearance="subtle" size="small" onClick={() => removeAttachmentAt(index)}>
                          Remove
                        </Button>
                      </li>
                    ))}
                  </ul>
                )}
              </div>
            </Field>
          </div>
        </div>

        <Divider />
        <CardFooter>
          <div style={{ display: "flex", width: "100%", justifyContent: "flex-end", gap: 8 }}>
            <Button appearance="secondary" onClick={resetForm}>
              Clear
            </Button>
            <Button appearance="primary" onClick={submitAgent}>
              Submit Agent
            </Button>
          </div>
        </CardFooter>
      </Card>

      {statusMessage && (
        <div className={styles.status} role="status" aria-live="polite">
          <MessageBar intent={statusIntent}>
            <MessageBarBody>{statusMessage}</MessageBarBody>
          </MessageBar>
        </div>
      )}
    </div>
  );
}
