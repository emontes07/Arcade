import * as React from "react";
import {
  Body1,
  Button,
  Card,
  CardFooter,
  CardHeader,
  Divider,
  Dropdown,
  Field,
  Input,
  MessageBar,
  MessageBarBody,
  Option,
  Select,
  Text,
  Textarea,
  Title1,
  makeStyles,
} from "@fluentui/react-components";
import { useAppSettings } from "../hooks/useAppSettings";
import { useCurrentUser } from "../hooks/useCurrentUser";
import { AgentAttachmentRecord, AgentRecord } from "../models/agent";
import { AGENT_TAG_OPTIONS, COMMUNITY_DEPARTMENT, dedupeTags, normalizeTag } from "../../data/taxonomy";

type RequiredFieldKey = "name" | "short" | "agentUrl" | "tags";
export type SubmitAgentMode = "create" | "edit";

export type SubmitAgentPageProps = {
  mode?: SubmitAgentMode;
  initialAgent?: AgentRecord | null;
  embedded?: boolean;
  onSaved?: (agent: AgentRecord, mode: SubmitAgentMode) => void;
  onCancel?: () => void;
};

type PendingFile = {
  id: string;
  name: string;
  contentType: string;
  size: number;
  url: string;
  file?: File;
  uploadedAt?: string;
  uploadedByUpn?: string;
  uploadedByName?: string;
};

type FormState = {
  name: string;
  short: string;
  longDescription: string;
  department: string;
  agentUrl: string;
  tags: string[];
  customTagText: string;
  requirementsText: string;
  promptsText: string;
  iconFile: PendingFile | null;
  screenshotFiles: PendingFile[];
  attachments: PendingFile[];
};

const useStyles = makeStyles({
  wrap: {
    display: "grid",
    gap: "16px",
  },
  formGrid: {
    display: "grid",
    gridTemplateColumns: "1fr 1fr",
    gap: "12px 16px",
    "@media (max-width: 860px)": {
      gridTemplateColumns: "1fr",
    },
  },
  full: {
    gridColumn: "1 / -1",
  },
  helperText: {
    color: "#5b5b66",
  },
  fileSection: {
    display: "grid",
    gap: "8px",
  },
  hiddenInput: {
    display: "none",
  },
  filesList: {
    listStyle: "none",
    margin: 0,
    padding: 0,
    display: "grid",
    gap: "6px",
  },
  fileItem: {
    display: "flex",
    alignItems: "center",
    justifyContent: "space-between",
    gap: "10px",
    padding: "8px 10px",
    borderRadius: "8px",
    border: "1px solid rgba(0, 0, 0, 0.08)",
    backgroundColor: "#f8fafc",
  },
  fileMeta: {
    display: "grid",
    gap: "2px",
    minWidth: 0,
  },
  status: {
    width: "min(420px, calc(100vw - 28px))",
  },
  tagsField: {
    display: "grid",
    gap: "8px",
  },
  tagsCustomRow: {
    display: "flex",
    gap: "8px",
    alignItems: "center",
    flexWrap: "wrap",
  },
  tagChips: {
    display: "flex",
    gap: "8px",
    flexWrap: "wrap",
  },
  tagChip: {
    display: "inline-flex",
    alignItems: "center",
    gap: "6px",
    padding: "4px 8px",
    borderRadius: "999px",
    backgroundColor: "#eaf3ff",
    color: "#0f6cbd",
    fontSize: "12px",
  },
  removeTagButton: {
    minWidth: "auto",
    padding: "0 2px",
    lineHeight: 1,
  },
});

const MAX_UPLOAD_BYTES = 4 * 1024 * 1024;
const ALLOWED_IMAGE_EXTENSIONS = new Set([".png", ".jpg", ".jpeg", ".webp", ".gif"]);
const ALLOWED_ATTACHMENT_EXTENSIONS = new Set([".png", ".jpg", ".jpeg", ".webp", ".gif", ".pdf"]);

function uid() {
  return crypto.randomUUID?.() ?? `${Date.now()}-${Math.random()}`;
}

function normalizeDisplayName(name: string, upn: string): string {
  const trimmed = (name || "").trim();
  if (trimmed && trimmed.toLowerCase() !== "unknown") {
    return trimmed;
  }
  return (upn || "").trim() || "unknown@unknown";
}

function splitLines(value: string): string[] {
  return value
    .split(/\r?\n/)
    .map((item) => item.trim())
    .filter(Boolean);
}

function normalizeText(value: string): string {
  return (value || "").trim().replace(/\s+/g, " ");
}

function dedupeTagsCaseInsensitive(tags: string[]): string[] {
  return dedupeTags(
    tags
      .map((tag) => normalizeText(tag))
      .filter(Boolean)
  );
}

function deriveSuggestedTags(): string[] {
  return dedupeTagsCaseInsensitive(AGENT_TAG_OPTIONS).sort((a, b) =>
    a.localeCompare(b, undefined, { sensitivity: "base" })
  );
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

function extensionFromFileName(name: string): string {
  const trimmed = (name || "").trim().toLowerCase();
  const index = trimmed.lastIndexOf(".");
  if (index < 0) return "";
  return trimmed.slice(index);
}

function isImageFile(file: File): boolean {
  const mime = (file.type || "").toLowerCase();
  if (mime.startsWith("image/")) return true;
  return ALLOWED_IMAGE_EXTENSIONS.has(extensionFromFileName(file.name));
}

function isAllowedAttachment(file: File): boolean {
  const mime = (file.type || "").toLowerCase();
  if (mime.startsWith("image/")) {
    return ALLOWED_ATTACHMENT_EXTENSIONS.has(extensionFromFileName(file.name));
  }
  if (mime === "application/pdf") {
    return true;
  }
  return extensionFromFileName(file.name) === ".pdf";
}

function guessContentTypeFromName(name: string): string {
  const lower = name.toLowerCase();
  if (lower.endsWith(".png")) return "image/png";
  if (lower.endsWith(".jpg") || lower.endsWith(".jpeg")) return "image/jpeg";
  if (lower.endsWith(".webp")) return "image/webp";
  if (lower.endsWith(".gif")) return "image/gif";
  if (lower.endsWith(".pdf")) return "application/pdf";
  return "application/octet-stream";
}

function filenameFromUrl(url: string, fallback: string): string {
  const trimmed = (url || "").trim();
  if (!trimmed) return fallback;
  try {
    const parsed = new URL(trimmed);
    const last = parsed.pathname.split("/").filter(Boolean).pop();
    return last || fallback;
  } catch {
    const last = trimmed.split("/").filter(Boolean).pop();
    return last || fallback;
  }
}

function isBlobUrl(url: string): boolean {
  return (url || "").startsWith("blob:");
}

function isPersistableUrl(url: string): boolean {
  const value = (url || "").trim();
  return !!value && !value.startsWith("blob:") && !value.startsWith("data:");
}

function toPendingFromUrl(url: string, fallbackName: string, index: number): PendingFile {
  const name = filenameFromUrl(url, fallbackName);
  return {
    id: `existing-${index}-${name}`,
    name,
    contentType: guessContentTypeFromName(name),
    size: 0,
    url,
  };
}

const EMPTY_FORM: FormState = {
  name: "",
  short: "",
  longDescription: "",
  department: COMMUNITY_DEPARTMENT,
  agentUrl: "",
  tags: [],
  customTagText: "",
  requirementsText: "",
  promptsText: "",
  iconFile: null,
  screenshotFiles: [],
  attachments: [],
};

function toFormState(agent: AgentRecord | null | undefined): FormState {
  if (!agent) return EMPTY_FORM;

  const iconFile = agent.iconUrl
    ? toPendingFromUrl(agent.iconUrl, `${agent.name || "agent"}-icon`, 0)
    : null;

  const screenshotFiles = (agent.screenshots || []).map((url, index) =>
    toPendingFromUrl(url, `${agent.name || "agent"}-screenshot-${index + 1}`, index)
  );

  const attachments = (agent.attachments || []).map((attachment, index) => ({
    id: attachment.id || `existing-attachment-${index}`,
    name: attachment.name,
    contentType: attachment.contentType || "application/octet-stream",
    size: Number.isFinite(attachment.size) ? Number(attachment.size) : 0,
    url: attachment.url,
    uploadedAt: attachment.uploadedAt,
    uploadedByUpn: attachment.uploadedByUpn,
    uploadedByName: attachment.uploadedByName,
  }));

  return {
    name: agent.name || "",
    short: agent.short || "",
    longDescription: agent.longDescription || "",
    department: agent.department || COMMUNITY_DEPARTMENT,
    agentUrl: agent.agentUrl || "",
    tags: dedupeTagsCaseInsensitive(agent.tags || []),
    customTagText: "",
    requirementsText: (agent.requirements || []).join("\n"),
    promptsText: (agent.prompts || []).join("\n"),
    iconFile,
    screenshotFiles,
    attachments,
  };
}

export default function SubmitAgentPage({
  mode = "create",
  initialAgent = null,
  embedded = false,
  onSaved,
  onCancel,
}: SubmitAgentPageProps) {
  const styles = useStyles();
  const currentUser = useCurrentUser();
  const { settings: appSettings } = useAppSettings();

  const iconInputRef = React.useRef<HTMLInputElement>(null);
  const screenshotInputRef = React.useRef<HTMLInputElement>(null);
  const attachmentsInputRef = React.useRef<HTMLInputElement>(null);

  const [form, setForm] = React.useState<FormState>(toFormState(mode === "edit" ? initialAgent : null));
  const [showErrors, setShowErrors] = React.useState(false);
  const [touched, setTouched] = React.useState<Record<RequiredFieldKey, boolean>>({
    name: false,
    short: false,
    agentUrl: false,
    tags: false,
  });
  const [statusMessage, setStatusMessage] = React.useState<string | null>(null);
  const [statusIntent, setStatusIntent] = React.useState<"success" | "error">("success");

  const suggestedTags = React.useMemo(() => deriveSuggestedTags(), []);
  const departmentOptions = React.useMemo(() => {
    const source = appSettings.departments && appSettings.departments.length > 0
      ? appSettings.departments
      : [COMMUNITY_DEPARTMENT];
    const withCommunity = source.some((item) => item.toLowerCase() === COMMUNITY_DEPARTMENT.toLowerCase())
      ? source
      : [COMMUNITY_DEPARTMENT, ...source];
    return dedupeTagsCaseInsensitive(withCommunity);
  }, [appSettings.departments]);
  const selectableTags = React.useMemo(
    () => dedupeTagsCaseInsensitive([...suggestedTags, ...form.tags]),
    [form.tags, suggestedTags]
  );

  React.useEffect(() => {
    if (mode === "edit") {
      setForm(toFormState(initialAgent));
      setShowErrors(false);
      setTouched({ name: false, short: false, agentUrl: false, tags: false });
      setStatusMessage(null);
    } else if (!embedded) {
      setForm(EMPTY_FORM);
    }
  }, [mode, initialAgent, embedded]);

  React.useEffect(() => {
    if (!statusMessage) return;
    const timeoutId = window.setTimeout(() => setStatusMessage(null), 2800);
    return () => window.clearTimeout(timeoutId);
  }, [statusMessage]);

  function revokeObjectUrl(url: string) {
    if (isBlobUrl(url)) {
      URL.revokeObjectURL(url);
    }
  }

  function setField<K extends keyof FormState>(key: K, value: FormState[K]) {
    setForm((current) => ({ ...current, [key]: value }));
  }

  function touch(field: RequiredFieldKey) {
    setTouched((current) => ({ ...current, [field]: true }));
  }

  function shouldShow(field: RequiredFieldKey): boolean {
    return showErrors || touched[field];
  }

  function setTags(nextTags: string[]) {
    setField("tags", dedupeTagsCaseInsensitive(nextTags));
    touch("tags");
  }

  function addCustomTag() {
    const custom = normalizeTag(form.customTagText);
    if (!custom) {
      touch("tags");
      return;
    }

    setTags([...form.tags, custom]);
    setField("customTagText", "");
  }

  function toPendingFiles(files: File[]): PendingFile[] {
    return files.map((file) => {
      const objectUrl = URL.createObjectURL(file);
      return {
        id: uid(),
        name: file.name,
        contentType: file.type || "application/octet-stream",
        size: file.size,
        url: objectUrl,
        file,
      };
    });
  }

  function onSelectIconFile(event: React.ChangeEvent<HTMLInputElement>) {
    const files = Array.from(event.target.files ?? []);
    event.target.value = "";
    if (files.length === 0) {
      console.warn("[submit-agent] icon picker changed with no files selected");
      setStatusIntent("error");
      setStatusMessage("No icon file selected.");
      return;
    }

    const [first] = files;
    if (!first || !isImageFile(first)) {
      setStatusIntent("error");
      setStatusMessage("Only image files are supported for the icon.");
      return;
    }
    if (first.size > MAX_UPLOAD_BYTES) {
      setStatusIntent("error");
      setStatusMessage("File too large (max 4MB).");
      return;
    }

    const [pending] = toPendingFiles([first]);
    if (form.iconFile) {
      revokeObjectUrl(form.iconFile.url);
    }
    setField("iconFile", pending);
  }

  function onSelectScreenshotFiles(event: React.ChangeEvent<HTMLInputElement>) {
    const files = Array.from(event.target.files ?? []);
    event.target.value = "";
    if (files.length === 0) {
      console.warn("[submit-agent] screenshot picker changed with no files selected");
      setStatusIntent("error");
      setStatusMessage("No screenshot files selected.");
      return;
    }

    const tooLarge = files.filter((file) => file.size > MAX_UPLOAD_BYTES);
    const valid = files.filter((file) => isImageFile(file) && file.size <= MAX_UPLOAD_BYTES);
    if (valid.length === 0) {
      setStatusIntent("error");
      setStatusMessage(tooLarge.length > 0 ? "File too large (max 4MB)." : "Only image files are supported for screenshots.");
      return;
    }

    const pending = toPendingFiles(valid);
    setField("screenshotFiles", [...form.screenshotFiles, ...pending]);

    const skipped = files.length - valid.length;
    if (skipped > 0) {
      setStatusIntent("success");
      setStatusMessage(`Added ${pending.length} screenshot(s). Skipped ${skipped} unsupported file(s).`);
    } else {
      setStatusIntent("success");
      setStatusMessage(`Added ${pending.length} screenshot(s).`);
    }
  }

  function onSelectAttachments(event: React.ChangeEvent<HTMLInputElement>) {
    const files = Array.from(event.target.files ?? []);
    event.target.value = "";
    if (files.length === 0) {
      console.warn("[submit-agent] attachment picker changed with no files selected");
      setStatusIntent("error");
      setStatusMessage("No attachment files selected.");
      return;
    }

    const tooLarge = files.filter((file) => file.size > MAX_UPLOAD_BYTES);
    const valid = files.filter((file) => isAllowedAttachment(file) && file.size <= MAX_UPLOAD_BYTES);
    if (valid.length === 0) {
      setStatusIntent("error");
      setStatusMessage(tooLarge.length > 0 ? "File too large (max 4MB)." : "Only image and PDF files are supported for attachments.");
      return;
    }

    const pending = toPendingFiles(valid);
    setField("attachments", [...form.attachments, ...pending]);

    const skipped = files.length - valid.length;
    if (skipped > 0) {
      setStatusIntent("success");
      setStatusMessage(`Added ${pending.length} attachment(s). Skipped ${skipped} unsupported file(s).`);
    } else {
      setStatusIntent("success");
      setStatusMessage(`Added ${pending.length} attachment(s).`);
    }
  }

  function removeIcon() {
    if (form.iconFile) {
      revokeObjectUrl(form.iconFile.url);
    }
    setField("iconFile", null);
  }

  function removeScreenshotAt(index: number) {
    const item = form.screenshotFiles[index];
    if (!item) return;
    revokeObjectUrl(item.url);
    setField(
      "screenshotFiles",
      form.screenshotFiles.filter((_, current) => current !== index)
    );
  }

  function removeAttachmentAt(index: number) {
    const item = form.attachments[index];
    if (!item) return;
    revokeObjectUrl(item.url);
    setField(
      "attachments",
      form.attachments.filter((_, current) => current !== index)
    );
  }

  function openPicker(ref: React.RefObject<HTMLInputElement>, label: string) {
    if (!ref.current) {
      console.warn(`[submit-agent] ${label} picker ref is unavailable`);
      setStatusIntent("error");
      setStatusMessage(`${label} picker is not available right now.`);
      return;
    }
    try {
      ref.current.click();
    } catch (error) {
      console.warn(`[submit-agent] failed to open ${label} picker`, error);
      setStatusIntent("error");
      setStatusMessage(`Could not open ${label} picker.`);
    }
  }

  const errors = {
    name: !form.name.trim() ? "Agent Name is required" : "",
    short: !form.short.trim() ? "Short Description is required" : "",
    agentUrl: !form.agentUrl.trim()
      ? "Agent URL is required"
      : !isHttpsUrl(form.agentUrl.trim())
        ? "Agent URL must be a valid https URL"
        : "",
    tags: form.tags.length === 0 ? "At least one tag is required." : "",
  };

  const hasErrors = Object.values(errors).some(Boolean);

  function clearTransientUrls() {
    if (form.iconFile) {
      revokeObjectUrl(form.iconFile.url);
    }
    form.screenshotFiles.forEach((file) => revokeObjectUrl(file.url));
    form.attachments.forEach((file) => revokeObjectUrl(file.url));
  }

  function resetForm() {
    clearTransientUrls();
    setForm(mode === "edit" ? toFormState(initialAgent) : EMPTY_FORM);
    setShowErrors(false);
    setTouched({ name: false, short: false, agentUrl: false, tags: false });
  }

  async function submitAgent() {
    setShowErrors(true);
    if (hasErrors) {
      setStatusIntent("error");
      setStatusMessage("Please fix validation errors and try again.");
      return;
    }

    const now = new Date().toISOString();
    const createdByUpn = (currentUser.upn || "").trim() || "unknown@unknown";
    const createdByName = normalizeDisplayName(currentUser.name, createdByUpn);
    const base = mode === "edit" ? initialAgent : null;
    const source = base?.source || "community";

    const screenshots = Array.from(
      new Set(
        form.screenshotFiles
          .filter((item) => !item.file)
          .map((item) => item.url)
          .filter(isPersistableUrl)
      )
    );
    const iconUrl =
      form.iconFile && !form.iconFile.file && isPersistableUrl(form.iconFile.url)
        ? form.iconFile.url
        : undefined;

    const existingAttachments: AgentAttachmentRecord[] = form.attachments
      .filter((file) => !file.file)
      .map((file) => ({
        id: file.id,
        name: file.name,
        contentType: file.contentType,
        url: file.url,
        size: file.size > 0 ? file.size : undefined,
        uploadedAt: file.uploadedAt || now,
        uploadedByUpn: file.uploadedByUpn || createdByUpn,
        uploadedByName: file.uploadedByName || createdByName,
      }))
      .filter((attachment) => isPersistableUrl(attachment.url));

    const record: AgentRecord = {
      id: base?.id || uid(),
      name: form.name.trim(),
      short: form.short.trim(),
      longDescription: form.longDescription.trim() || undefined,
      iconUrl,
      screenshots,
      prompts: splitLines(form.promptsText),
      author: source === "community" ? COMMUNITY_DEPARTMENT : (base?.author || createdByName || createdByUpn),
      department: form.department.trim() || COMMUNITY_DEPARTMENT,
      source,
      requirements: splitLines(form.requirementsText),
      tags: dedupeTagsCaseInsensitive(form.tags),
      agentUrl: form.agentUrl.trim(),
      createdByUpn: base?.createdByUpn || createdByUpn,
      createdByName: base?.createdByName || createdByName,
      createdAt: base?.createdAt || now,
      updatedAt: now,
      attachments: existingAttachments,
    };

    try {
      const method = mode === "edit" ? "PUT" : "POST";
      const endpoint = mode === "edit" && base
        ? `/api/agents/${encodeURIComponent(base.id)}`
        : "/api/agents";

      const response = await fetch(endpoint, {
        method,
        headers: {
          "Content-Type": "application/json",
          "x-user-upn": currentUser.upn,
          "x-user-name": currentUser.name,
        },
        body: JSON.stringify(record),
      });

      const payload = (await response.json().catch(() => null)) as
        | (AgentRecord & { error?: unknown })
        | { error?: unknown }
        | null;

      if (!response.ok) {
        const message =
          payload && typeof payload === "object" && typeof payload.error === "string"
            ? payload.error
            : mode === "edit"
              ? "Could not save agent changes right now."
              : "Could not submit agent right now.";
        setStatusIntent("error");
        setStatusMessage(message);
        return;
      }

      const uploadAgentIcon = async (agentId: string, file: File): Promise<AgentRecord | null> => {
        const formData = new FormData();
        formData.append("file", file, file.name);
        const iconResponse = await fetch(`/api/agents/${encodeURIComponent(agentId)}/icon`, {
          method: "POST",
          headers: {
            "x-user-upn": currentUser.upn,
            "x-user-name": currentUser.name,
          },
          body: formData,
        });
        const iconPayload = (await iconResponse.json().catch(() => null)) as
          | (AgentRecord & { error?: unknown })
          | { error?: unknown }
          | null;
        if (!iconResponse.ok) {
          const message =
            iconPayload && typeof iconPayload === "object" && typeof iconPayload.error === "string"
              ? iconPayload.error
              : "Agent icon upload failed.";
          throw new Error(message);
        }
        return iconPayload as AgentRecord;
      };

      const uploadAttachment = async (agentId: string, file: File): Promise<AgentRecord | null> => {
        const formData = new FormData();
        formData.append("file", file, file.name);
        const attachmentResponse = await fetch(`/api/agents/${encodeURIComponent(agentId)}/attachments`, {
          method: "POST",
          headers: {
            "x-user-upn": currentUser.upn,
            "x-user-name": currentUser.name,
          },
          body: formData,
        });
        const attachmentPayload = (await attachmentResponse.json().catch(() => null)) as
          | (AgentRecord & { error?: unknown })
          | { error?: unknown }
          | null;
        if (!attachmentResponse.ok) {
          const message =
            attachmentPayload &&
            typeof attachmentPayload === "object" &&
            typeof attachmentPayload.error === "string"
              ? attachmentPayload.error
              : "Attachment upload failed.";
          throw new Error(message);
        }
        return attachmentPayload as AgentRecord;
      };

      const uploadScreenshot = async (agentId: string, file: File): Promise<AgentRecord | null> => {
        const formData = new FormData();
        formData.append("file", file, file.name);
        const screenshotResponse = await fetch(`/api/agents/${encodeURIComponent(agentId)}/screenshots`, {
          method: "POST",
          headers: {
            "x-user-upn": currentUser.upn,
            "x-user-name": currentUser.name,
          },
          body: formData,
        });
        const screenshotPayload = (await screenshotResponse.json().catch(() => null)) as
          | (AgentRecord & { error?: unknown })
          | { error?: unknown }
          | null;
        if (!screenshotResponse.ok) {
          const message =
            screenshotPayload &&
            typeof screenshotPayload === "object" &&
            typeof screenshotPayload.error === "string"
              ? screenshotPayload.error
              : "Screenshot upload failed.";
          throw new Error(message);
        }
        return screenshotPayload as AgentRecord;
      };

      let saved = payload as AgentRecord;
      const selectedIconFile = form.iconFile?.file || null;
      const pendingScreenshotFiles = form.screenshotFiles
        .filter((item) => !!item.file)
        .map((item) => item.file as File);
      const pendingAttachmentFiles = form.attachments
        .filter((item) => !!item.file)
        .map((item) => item.file as File);

      let uploadFailureMessage: string | null = null;
      try {
        if (selectedIconFile) {
          setStatusIntent("success");
          setStatusMessage("Uploading icon...");
          const iconUpdated = await uploadAgentIcon(saved.id, selectedIconFile);
          if (iconUpdated) {
            saved = iconUpdated;
          }
        }
        for (let index = 0; index < pendingScreenshotFiles.length; index += 1) {
          const file = pendingScreenshotFiles[index];
          setStatusIntent("success");
          setStatusMessage(`Uploading screenshot ${index + 1}/${pendingScreenshotFiles.length}...`);
          const updated = await uploadScreenshot(saved.id, file);
          if (updated) {
            saved = updated;
          }
        }
        for (let index = 0; index < pendingAttachmentFiles.length; index += 1) {
          const file = pendingAttachmentFiles[index];
          setStatusIntent("success");
          setStatusMessage(`Uploading attachment ${index + 1}/${pendingAttachmentFiles.length}...`);
          const updated = await uploadAttachment(saved.id, file);
          if (updated) {
            saved = updated;
          }
        }
      } catch (uploadError) {
        uploadFailureMessage = uploadError instanceof Error
          ? uploadError.message
          : "Agent saved, but file upload failed.";
      }

      if (uploadFailureMessage) {
        setStatusIntent("error");
        setStatusMessage(uploadFailureMessage);
      } else {
        setStatusIntent("success");
        setStatusMessage(mode === "edit" ? "Agent updated." : "Agent submitted.");
      }
      setShowErrors(false);
      setTouched({ name: false, short: false, agentUrl: false, tags: false });

      if (mode === "create") {
        setForm(EMPTY_FORM);
      }

      if (saved && onSaved) {
        onSaved(saved, mode);
      }
    } catch {
      setStatusIntent("error");
      setStatusMessage(
        mode === "edit"
          ? "Could not save agent changes right now."
          : "Could not submit agent right now."
      );
    }
  }

  const submitLabel = mode === "edit" ? "Save Changes" : "Submit Agent";

  return (
    <div className={styles.wrap}>
      {!embedded && (
        <div style={{ display: "grid", gap: 6 }}>
          <Title1 style={{ display: "block", marginBottom: 6 }}>Submit Agent</Title1>
          <Body1 style={{ display: "block", marginBottom: 0 }}>
            Submit a new agent so others can discover and reuse it.
          </Body1>
        </div>
      )}

      <Card>
        <CardHeader />
        <Divider />

        <div style={{ padding: 16 }}>
          <div className={styles.formGrid}>
            <Field label="Agent Name" required validationMessage={shouldShow("name") ? errors.name : ""}>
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
                maxLength={140}
                placeholder="Describe what this agent does"
              />
              <Text size={200} className={styles.helperText}>
                Max 140 characters ({form.short.length}/140).
              </Text>
            </Field>

            <Field className={styles.full} label="Long Description (optional)">
              <Textarea
                value={form.longDescription}
                onChange={(_, data) => setField("longDescription", data.value)}
                resize="vertical"
                placeholder="Add richer context, usage guidance, and examples."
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

            <Field label="Department">
              <Select
                value={form.department}
                onChange={(event) => setField("department", event.target.value)}
              >
                {departmentOptions.map((department) => (
                  <option key={department} value={department}>
                    {department}
                  </option>
                ))}
              </Select>
            </Field>

            <Field className={styles.full} label="Attribution">
              <Text className={styles.helperText} size={200}>
                Saved by {normalizeDisplayName(currentUser.name, currentUser.upn)}.
              </Text>
            </Field>

            <Field
              className={styles.full}
              label="Tags"
              required
              validationMessage={shouldShow("tags") ? errors.tags : ""}
            >
              <div className={styles.tagsField}>
                <Dropdown
                  multiselect
                  selectedOptions={form.tags}
                  placeholder="Select one or more tags"
                  onOptionSelect={(_, data) => setTags((data.selectedOptions || []) as string[])}
                  onBlur={() => touch("tags")}
                >
                  {selectableTags.map((tag) => (
                    <Option key={tag} value={tag}>
                      {tag}
                    </Option>
                  ))}
                </Dropdown>

                <div className={styles.tagsCustomRow}>
                  <Input
                    value={form.customTagText}
                    onChange={(_, data) => setField("customTagText", data.value)}
                    onKeyDown={(event) => {
                      if (event.key === "Enter") {
                        event.preventDefault();
                        addCustomTag();
                      }
                    }}
                    placeholder="Add custom tag"
                  />
                  <Button type="button" appearance="secondary" onClick={addCustomTag}>
                    Add tag
                  </Button>
                </div>

                <div className={styles.tagChips}>
                  {form.tags.map((tag) => (
                    <span key={tag} className={styles.tagChip}>
                      {tag}
                      <Button
                        type="button"
                        className={styles.removeTagButton}
                        appearance="transparent"
                        size="small"
                        onClick={() => setTags(form.tags.filter((item) => item !== tag))}
                        aria-label={`Remove ${tag}`}
                      >
                        x
                      </Button>
                    </span>
                  ))}
                </div>
              </div>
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

            <Field className={styles.full} label="Agent icon (recommended)">
              <div className={styles.fileSection}>
                <input
                  ref={iconInputRef}
                  type="file"
                  accept="image/*"
                  className={styles.hiddenInput}
                  onChange={onSelectIconFile}
                />

                <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                  <Button type="button" appearance="secondary" onClick={() => openPicker(iconInputRef, "Icon")}>
                    Choose icon
                  </Button>
                  {form.iconFile && (
                    <Button type="button" appearance="subtle" onClick={removeIcon}>
                      Remove icon
                    </Button>
                  )}
                </div>

                {form.iconFile ? (
                  <div className={styles.fileItem}>
                    <div className={styles.fileMeta}>
                      <Text block weight="semibold">
                        {form.iconFile.name}
                      </Text>
                      <Text size={100}>{formatBytes(form.iconFile.size)}</Text>
                    </div>
                  </div>
                ) : (
                  <Text size={200}>No icon selected.</Text>
                )}
              </div>
            </Field>

            <Field className={styles.full} label="Agent screenshots (optional)">
              <div className={styles.fileSection}>
                <input
                  ref={screenshotInputRef}
                  type="file"
                  accept="image/*"
                  multiple
                  className={styles.hiddenInput}
                  onChange={onSelectScreenshotFiles}
                />

                <Button type="button" appearance="secondary" onClick={() => openPicker(screenshotInputRef, "Screenshot")}>
                  Add screenshot files
                </Button>

                {form.screenshotFiles.length === 0 ? (
                  <Text size={200}>No screenshot files selected.</Text>
                ) : (
                  <ul className={styles.filesList}>
                    {form.screenshotFiles.map((file, index) => (
                      <li key={file.id} className={styles.fileItem}>
                        <div className={styles.fileMeta}>
                          <Text block weight="semibold">
                            {file.name}
                          </Text>
                          <Text size={100}>{formatBytes(file.size)}</Text>
                        </div>
                        <Button type="button" appearance="subtle" size="small" onClick={() => removeScreenshotAt(index)}>
                          Remove
                        </Button>
                      </li>
                    ))}
                  </ul>
                )}
              </div>
            </Field>

            <Field className={styles.full} label="Attachments (images/PDF)">
              <div className={styles.fileSection}>
                <input
                  ref={attachmentsInputRef}
                  type="file"
                  accept=".png,.jpg,.jpeg,.webp,.gif,.pdf"
                  multiple
                  className={styles.hiddenInput}
                  onChange={onSelectAttachments}
                />

                <Button type="button" appearance="secondary" onClick={() => openPicker(attachmentsInputRef, "Attachment")}>
                  Add files
                </Button>

                {form.attachments.length === 0 ? (
                  <Text size={200}>No attachments selected.</Text>
                ) : (
                  <ul className={styles.filesList}>
                    {form.attachments.map((file, index) => (
                      <li key={file.id} className={styles.fileItem}>
                        <div className={styles.fileMeta}>
                          <Text block weight="semibold">
                            {file.name}
                          </Text>
                          <Text size={100}>{formatBytes(file.size)}</Text>
                        </div>
                        <Button type="button" appearance="subtle" size="small" onClick={() => removeAttachmentAt(index)}>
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
            {onCancel && (
              <Button type="button" appearance="secondary" onClick={onCancel}>
                Cancel
              </Button>
            )}
            <Button type="button" appearance="secondary" onClick={resetForm}>
              {mode === "edit" ? "Reset" : "Clear"}
            </Button>
            <Button type="button" appearance="primary" onClick={submitAgent}>
              {submitLabel}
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
