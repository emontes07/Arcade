import * as React from "react";
import {
  Button,
  Dialog,
  DialogActions,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
  Dropdown,
  Field,
  Input,
  makeStyles,
  Option,
  Text,
  Textarea,
} from "@fluentui/react-components";
import { APP_OPTIONS, DEPARTMENT_OPTIONS, normalizeTag, normalizeTags } from "../../../data/taxonomy";
import { compressCoverImage } from "../../utils/imageProcessing";
import defaultPromptImage from "../../assets/prompt-default.png";

const COVER_IMAGE_TYPES = new Set([
  "image/png",
  "image/jpeg",
  "image/jpg",
  "image/webp",
]);
const MAX_ATTACHMENT_BYTES = 4 * 1024 * 1024;
const ALLOWED_ATTACHMENT_EXTENSIONS = new Set([".png", ".jpg", ".jpeg", ".gif", ".pdf"]);
const ALLOWED_ATTACHMENT_MIME_TYPES = new Set([
  "image/png",
  "image/jpeg",
  "image/jpg",
  "image/gif",
  "application/pdf",
]);

type SubmitValues = {
  app: string;
  agentId: string;
  agentName: string;
  agentUrl: string;
  team: string;
  title: string;
  promptText: string;
  tags: string[];
  customTagText: string;
  coverImageUrl: string;
  attachments: File[];
};

type Props = {
  open: boolean;
  values: SubmitValues;
  onOpenChange: (open: boolean) => void;
  onChange: (values: SubmitValues) => void;
  onSubmit: () => void;
  mode?: "create" | "edit";
  suggestedTags?: string[];
  mediaUploadEnabled?: boolean;
  appOptions?: string[];
  agentOptions?: Array<{ id: string; name: string; agentUrl?: string }>;
  departmentOptions?: string[];
  onValidationMessage?: (message: string) => void;
};

const useStyles = makeStyles({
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

export default function PromptSubmitDialog(props: Props) {
  const styles = useStyles();
  const { values } = props;
  const mode = props.mode ?? "create";
  const isEdit = mode === "edit";
  const coverInputRef = React.useRef<HTMLInputElement>(null);
  const fileInputRef = React.useRef<HTMLInputElement>(null);
  const [coverImageError, setCoverImageError] = React.useState<string | null>(null);
  const [attachmentsStatus, setAttachmentsStatus] = React.useState<string>("");
  const [attachmentsError, setAttachmentsError] = React.useState<string | null>(null);
  const mediaUploadEnabled = props.mediaUploadEnabled ?? true;

  React.useEffect(() => {
    if (!props.open) {
      setAttachmentsStatus("");
      setAttachmentsError(null);
      return;
    }
    setAttachmentsStatus(`${values.attachments.length} file${values.attachments.length === 1 ? "" : "s"} selected.`);
  }, [props.open, values.attachments.length]);

  const hasErrors =
    !values.app.trim() ||
    !values.team.trim() ||
    !values.title.trim() ||
    !values.promptText.trim() ||
    values.tags.length === 0;

  function setValues(patch: Partial<SubmitValues>) {
    props.onChange({ ...values, ...patch });
  }

  function setField<K extends keyof SubmitValues>(key: K, value: SubmitValues[K]) {
    setValues({ [key]: value } as Partial<SubmitValues>);
  }

  function toTagStrings(items: unknown[]): string[] {
    return items
      .map((item) => (typeof item === "string" ? item : String(item ?? "")))
      .map((item) => item.trim())
      .filter(Boolean);
  }

  function setTags(nextTags: unknown[]) {
    setField("tags", normalizeTags(toTagStrings(nextTags)));
  }

  function addCustomTag() {
    const nextTag = normalizeTag(values.customTagText);
    if (!nextTag) return;

    setValues({
      tags: normalizeTags([...values.tags, nextTag]),
      customTagText: "",
    });
  }

  async function onSelectCoverImage(event: React.ChangeEvent<HTMLInputElement>) {
    if (!mediaUploadEnabled) {
      event.target.value = "";
      return;
    }
    const file = event.target.files?.[0];
    event.target.value = "";
    if (!file) return;

    if (!COVER_IMAGE_TYPES.has((file.type || "").toLowerCase())) {
      const message = "Please choose a PNG, JPG, or WEBP image.";
      setCoverImageError(message);
      setField("coverImageUrl", "");
      props.onValidationMessage?.(message);
      return;
    }

    try {
      const result = await compressCoverImage(file);
      const dataUrl = result.dataUrl;

      if (!dataUrl) {
        const message = "Could not load image preview.";
        setCoverImageError(message);
        setField("coverImageUrl", "");
        props.onValidationMessage?.(message);
        return;
      }
      setCoverImageError(null);
      setField("coverImageUrl", dataUrl);
    } catch (error: unknown) {
      const message = error instanceof Error ? error.message : "Could not load image preview.";
      setCoverImageError(message);
      setField("coverImageUrl", "");
      props.onValidationMessage?.(message);
    }
  }

  function removeCoverImage() {
    if (!mediaUploadEnabled) return;
    setCoverImageError(null);
    setField("coverImageUrl", "");
  }

  function formatBytes(size: number): string {
    if (!Number.isFinite(size) || size < 0) return "0 B";
    if (size < 1024) return `${size} B`;
    if (size < 1024 * 1024) return `${(size / 1024).toFixed(1)} KB`;
    return `${(size / (1024 * 1024)).toFixed(1)} MB`;
  }

  function extensionFromName(name: string): string {
    const trimmed = (name || "").trim().toLowerCase();
    const idx = trimmed.lastIndexOf(".");
    if (idx < 0) return "";
    return trimmed.slice(idx);
  }

  function isAllowedAttachment(file: File): boolean {
    const extension = extensionFromName(file.name);
    const mimeType = (file.type || "").trim().toLowerCase();
    return ALLOWED_ATTACHMENT_EXTENSIONS.has(extension) || ALLOWED_ATTACHMENT_MIME_TYPES.has(mimeType);
  }

  function openFilePicker(ref: React.RefObject<HTMLInputElement>, controlName: string) {
    if (!mediaUploadEnabled) return;
    if (!ref.current) {
      const message = `${controlName} picker is not available right now. Please try again.`;
      console.warn(`[prompt-submit] ${message}`);
      setAttachmentsError(message);
      props.onValidationMessage?.(message);
      return;
    }
    try {
      ref.current.click();
    } catch (error) {
      const message = `${controlName} picker could not be opened. Please try again.`;
      console.warn("[prompt-submit] file picker open failed", { controlName, error });
      setAttachmentsError(message);
      props.onValidationMessage?.(message);
    }
  }

  function onSelectAttachments(event: React.ChangeEvent<HTMLInputElement>) {
    if (!mediaUploadEnabled) {
      event.target.value = "";
      return;
    }
    const files = Array.from(event.target.files ?? []);
    event.target.value = "";
    if (files.length === 0) {
      console.warn("[prompt-submit] attachment picker changed with no files selected");
      setAttachmentsStatus("No files selected.");
      return;
    }

    const accepted: File[] = [];
    const rejectedOversize: string[] = [];
    const rejectedType: string[] = [];

    for (const file of files) {
      if (file.size > MAX_ATTACHMENT_BYTES) {
        rejectedOversize.push(file.name);
        continue;
      }
      if (!isAllowedAttachment(file)) {
        rejectedType.push(file.name);
        continue;
      }
      accepted.push(file);
    }

    if (accepted.length > 0) {
      setField("attachments", [...values.attachments, ...accepted]);
      const nextTotal = values.attachments.length + accepted.length;
      setAttachmentsStatus(`${nextTotal} file${nextTotal === 1 ? "" : "s"} selected.`);
      setAttachmentsError(null);
    }

    if (rejectedOversize.length > 0 || rejectedType.length > 0) {
      const parts: string[] = [];
      if (rejectedOversize.length > 0) {
        parts.push(`File too large (max 4MB): ${rejectedOversize.join(", ")}`);
      }
      if (rejectedType.length > 0) {
        parts.push(`Unsupported file type: ${rejectedType.join(", ")}.`);
      }
      const message = parts.join(" ");
      setAttachmentsError(message);
      props.onValidationMessage?.(message);
    }
  }

  function removeAttachmentAt(index: number) {
    if (!mediaUploadEnabled) return;
    const next = values.attachments.filter((_, current) => current !== index);
    setField("attachments", next);
    setAttachmentsStatus(`${next.length} file${next.length === 1 ? "" : "s"} selected.`);
  }

  const selectableTags = React.useMemo(
    () => normalizeTags([...(props.suggestedTags || []), ...values.tags]),
    [props.suggestedTags, values.tags]
  );
  const appOptions = props.appOptions && props.appOptions.length > 0 ? props.appOptions : APP_OPTIONS;
  const agentOptions = Array.isArray(props.agentOptions) ? props.agentOptions : [];
  const departmentOptions =
    props.departmentOptions && props.departmentOptions.length > 0
      ? props.departmentOptions
      : DEPARTMENT_OPTIONS;
  const selectedAgentLabel = values.agentId
    ? agentOptions.find((agent) => agent.id === values.agentId)?.name || values.agentName || values.agentId
    : "No agent";

  return (
    <Dialog open={props.open} onOpenChange={(_, data) => props.onOpenChange(data.open)}>
      <DialogSurface className="prompt-submit-dialog">
        <DialogBody>
          <DialogTitle>{isEdit ? "Edit prompt" : "Submit your own prompt"}</DialogTitle>
          <DialogContent>
            <div className="prompt-submit-form">
              <Field label="App" required>
                <Dropdown
                  selectedOptions={values.app ? [values.app] : []}
                  value={values.app}
                  placeholder="Select app"
                  onOptionSelect={(_, data) => setField("app", data.optionValue ?? "")}
                >
                  {appOptions.map((app) => (
                    <Option key={app} value={app}>
                      {app}
                    </Option>
                  ))}
                </Dropdown>
              </Field>
              <Field label="Department" required>
                <Dropdown
                  selectedOptions={values.team ? [values.team] : []}
                  value={values.team}
                  placeholder="Select department"
                  onOptionSelect={(_, data) => setField("team", data.optionValue ?? "")}
                >
                  {departmentOptions.map((department) => (
                    <Option key={department} value={department}>
                      {department}
                    </Option>
                  ))}
                </Dropdown>
              </Field>
              <Field label="Agent (optional)">
                <Dropdown
                  selectedOptions={values.agentId ? [values.agentId] : []}
                  value={selectedAgentLabel}
                  placeholder="No agent"
                  onOptionSelect={(_, data) => {
                    const nextId = data.optionValue ?? "";
                    if (!nextId) {
                      setValues({ agentId: "", agentName: "", agentUrl: "" });
                      return;
                    }
                    const selected = agentOptions.find((agent) => agent.id === nextId);
                    setValues({
                      agentId: nextId,
                      agentName: selected?.name || "",
                      agentUrl: selected?.agentUrl || "",
                    });
                  }}
                >
                  <Option value="">No agent</Option>
                  {agentOptions.map((agent) => (
                    <Option key={agent.id} value={agent.id}>
                      {agent.name}
                    </Option>
                  ))}
                </Dropdown>
              </Field>
              <Field label="Add an image to represent your prompt">
                <div className="prompt-submit-cover">
                  <input
                    ref={coverInputRef}
                    type="file"
                    accept="image/png,image/jpeg,image/webp"
                    className="prompt-submit-cover-input"
                    onChange={onSelectCoverImage}
                    disabled={!mediaUploadEnabled}
                  />
                  <div className="prompt-submit-cover-actions">
                    <Button type="button" appearance="secondary" onClick={() => openFilePicker(coverInputRef, "Cover image")} disabled={!mediaUploadEnabled}>
                      Choose image
                    </Button>
                    {values.coverImageUrl && mediaUploadEnabled && (
                      <Button type="button" appearance="subtle" onClick={removeCoverImage} disabled={!mediaUploadEnabled}>
                        Remove image
                      </Button>
                    )}
                  </div>
                  <div className="prompt-submit-cover-preview-wrap">
                    <img
                      className="prompt-submit-cover-preview"
                      src={values.coverImageUrl || defaultPromptImage}
                      alt="Prompt cover preview"
                    />
                  </div>
                  {!values.coverImageUrl && (
                    <Text size={200} className="prompt-submit-cover-caption">
                      Default image
                    </Text>
                  )}
                  <Text size={200} className="prompt-submit-cover-caption">
                    Image will be automatically resized for best performance.
                  </Text>
                  {coverImageError && (
                    <Text size={200} className="prompt-submit-cover-error">
                      {coverImageError}
                    </Text>
                  )}
                  {!mediaUploadEnabled && (
                    <Text size={200} className="prompt-submit-cover-caption">
                      Images and attachments will be enabled in a later milestone.
                    </Text>
                  )}
                </div>
              </Field>
              <Field label="Title" required>
                <Input value={values.title} onChange={(_, data) => setField("title", data.value)} />
              </Field>
              <Field label="Prompt text" required>
                <Textarea
                  value={values.promptText}
                  onChange={(_, data) => setField("promptText", data.value)}
                  resize="vertical"
                />
              </Field>
              <Field
                label="Tags"
                required
                validationState={values.tags.length > 0 ? "none" : "error"}
                validationMessage={values.tags.length > 0 ? undefined : "Select at least 1 tag"}
              >
                <div className={styles.tagsField}>
                  <Dropdown
                    multiselect
                    selectedOptions={values.tags}
                    placeholder="Select one or more tags"
                    onOptionSelect={(_, data) => setTags(data.selectedOptions || [])}
                  >
                    {selectableTags.map((tag) => (
                      <Option key={tag} value={tag}>
                        {tag}
                      </Option>
                    ))}
                  </Dropdown>
                  <div className={styles.tagsCustomRow}>
                    <Input
                      value={values.customTagText}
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
                    {values.tags.map((tag) => (
                      <span key={tag} className={styles.tagChip}>
                        {tag}
                        <Button
                          type="button"
                          className={styles.removeTagButton}
                          appearance="transparent"
                          size="small"
                          onClick={() => setTags(values.tags.filter((item) => item !== tag))}
                          aria-label={`Remove ${tag}`}
                        >
                          x
                        </Button>
                      </span>
                    ))}
                  </div>
                </div>
              </Field>
              <Field label="Attachments (images/PDF)">
                <div className="prompt-submit-attachments">
                  <input
                    ref={fileInputRef}
                    type="file"
                    multiple
                    accept=".png,.jpg,.jpeg,.gif,.pdf"
                    className="prompt-submit-attachments-input"
                    onChange={onSelectAttachments}
                    disabled={!mediaUploadEnabled}
                  />
                  <Button type="button" appearance="secondary" onClick={() => openFilePicker(fileInputRef, "Attachment")} disabled={!mediaUploadEnabled}>
                    Add files
                  </Button>
                  <Text size={200} className="prompt-submit-attachments-empty">
                    {attachmentsStatus || `${values.attachments.length} file${values.attachments.length === 1 ? "" : "s"} selected.`}
                  </Text>
                  {!mediaUploadEnabled && (
                    <Text size={200} className="prompt-submit-attachments-empty">
                      Images and attachments will be enabled in a later milestone.
                    </Text>
                  )}
                  {values.attachments.length === 0 ? (
                    <Text size={200} className="prompt-submit-attachments-empty">
                      No attachments selected.
                    </Text>
                  ) : (
                    <ul className="prompt-submit-attachments-list">
                      {values.attachments.map((file, index) => (
                        <li key={`${file.name}-${file.size}-${index}`} className="prompt-submit-attachment-item">
                          <Text size={200}>
                            {file.name} ({formatBytes(file.size)})
                          </Text>
                          <Button type="button" appearance="subtle" size="small" onClick={() => removeAttachmentAt(index)} disabled={!mediaUploadEnabled}>
                            Remove
                          </Button>
                        </li>
                      ))}
                    </ul>
                  )}
                  {attachmentsError && (
                    <Text size={200} className="prompt-submit-cover-error">
                      {attachmentsError}
                    </Text>
                  )}
                </div>
              </Field>
            </div>
          </DialogContent>
          <DialogActions>
            <Button type="button" appearance="secondary" onClick={() => props.onOpenChange(false)}>
              Cancel
            </Button>
            <Button type="button" appearance="primary" onClick={props.onSubmit} disabled={hasErrors}>
              {isEdit ? "Save" : "Submit"}
            </Button>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}
