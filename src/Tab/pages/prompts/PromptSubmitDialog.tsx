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
import defaultPromptImage from "../../assets/prompt-default.png";

const COVER_IMAGE_TYPES = new Set([
  "image/png",
  "image/jpeg",
  "image/webp",
]);
const MAX_HERO_IMAGE_BYTES = 2_000_000;
const HERO_IMAGE_TOO_LARGE_MESSAGE = "Cover image is too large (max 2MB). Choose a smaller image.";
const MAX_COVER_DIMENSION_PX = 1280;

type SubmitValues = {
  app: string;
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
  const mediaUploadEnabled = props.mediaUploadEnabled ?? true;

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

  function estimateDataUrlBytes(dataUrl: string): number {
    const commaIndex = dataUrl.indexOf(",");
    if (commaIndex < 0) return dataUrl.length;
    const base64 = dataUrl.slice(commaIndex + 1);
    const padding = base64.endsWith("==") ? 2 : base64.endsWith("=") ? 1 : 0;
    return Math.floor((base64.length * 3) / 4) - padding;
  }

  function loadImageFromFile(file: File): Promise<HTMLImageElement> {
    return new Promise((resolve, reject) => {
      const image = new Image();
      const objectUrl = URL.createObjectURL(file);
      image.onerror = () => {
        URL.revokeObjectURL(objectUrl);
        reject(new Error("Could not read image."));
      };
      image.onload = () => {
        URL.revokeObjectURL(objectUrl);
        resolve(image);
      };
      image.src = objectUrl;
    });
  }

  async function compressCoverImageToDataUrl(file: File): Promise<string> {
    const image = await loadImageFromFile(file);
    const canvas = document.createElement("canvas");
    const context = canvas.getContext("2d");
    if (!context) throw new Error("Could not load image preview.");

    const sourceWidth = image.naturalWidth || image.width;
    const sourceHeight = image.naturalHeight || image.height;
    const maxSourceSide = Math.max(sourceWidth, sourceHeight);
    const initialScale = maxSourceSide > MAX_COVER_DIMENSION_PX ? MAX_COVER_DIMENSION_PX / maxSourceSide : 1;

    let targetWidth = Math.max(1, Math.round(sourceWidth * initialScale));
    let targetHeight = Math.max(1, Math.round(sourceHeight * initialScale));

    const qualities = [0.85, 0.75, 0.65, 0.55, 0.45, 0.35, 0.25, 0.2];

    for (let pass = 0; pass < 6; pass += 1) {
      canvas.width = targetWidth;
      canvas.height = targetHeight;
      context.clearRect(0, 0, targetWidth, targetHeight);
      context.drawImage(image, 0, 0, targetWidth, targetHeight);

      for (const quality of qualities) {
        const candidate = canvas.toDataURL("image/webp", quality);
        if (estimateDataUrlBytes(candidate) <= MAX_HERO_IMAGE_BYTES) {
          return candidate;
        }
      }

      targetWidth = Math.max(1, Math.round(targetWidth * 0.75));
      targetHeight = Math.max(1, Math.round(targetHeight * 0.75));
    }

    return canvas.toDataURL("image/webp", 0.3);
  }

  function readFileAsDataUrl(file: File): Promise<string> {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onerror = () => reject(new Error("Could not read image."));
      reader.onload = () => resolve(typeof reader.result === "string" ? reader.result : "");
      reader.readAsDataURL(file);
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
      props.onValidationMessage?.(message);
      return;
    }

    if (file.size > MAX_HERO_IMAGE_BYTES) {
      setCoverImageError(HERO_IMAGE_TOO_LARGE_MESSAGE);
      props.onValidationMessage?.(HERO_IMAGE_TOO_LARGE_MESSAGE);
      return;
    }

    try {
      const originalDataUrl = await readFileAsDataUrl(file);
      const dataUrl =
        estimateDataUrlBytes(originalDataUrl) > MAX_HERO_IMAGE_BYTES
          ? await compressCoverImageToDataUrl(file)
          : originalDataUrl;

      if (!dataUrl) {
        setCoverImageError("Could not load image preview.");
        return;
      }
      if (estimateDataUrlBytes(dataUrl) > MAX_HERO_IMAGE_BYTES) {
        setCoverImageError(HERO_IMAGE_TOO_LARGE_MESSAGE);
        props.onValidationMessage?.(HERO_IMAGE_TOO_LARGE_MESSAGE);
        return;
      }
      setCoverImageError(null);
      setField("coverImageUrl", dataUrl);
    } catch {
      const message = "Could not load image preview.";
      setCoverImageError(message);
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

  function onSelectAttachments(event: React.ChangeEvent<HTMLInputElement>) {
    if (!mediaUploadEnabled) {
      event.target.value = "";
      return;
    }
    const files = Array.from(event.target.files ?? []);
    event.target.value = "";
    if (files.length === 0) return;
    setField("attachments", [...values.attachments, ...files]);
  }

  function removeAttachmentAt(index: number) {
    if (!mediaUploadEnabled) return;
    setField(
      "attachments",
      values.attachments.filter((_, current) => current !== index)
    );
  }

  const selectableTags = React.useMemo(
    () => normalizeTags([...(props.suggestedTags || []), ...values.tags]),
    [props.suggestedTags, values.tags]
  );
  const appOptions = props.appOptions && props.appOptions.length > 0 ? props.appOptions : APP_OPTIONS;
  const departmentOptions =
    props.departmentOptions && props.departmentOptions.length > 0
      ? props.departmentOptions
      : DEPARTMENT_OPTIONS;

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
                    <Button appearance="secondary" onClick={() => coverInputRef.current?.click()} disabled={!mediaUploadEnabled}>
                      Choose image
                    </Button>
                    {values.coverImageUrl && mediaUploadEnabled && (
                      <Button appearance="subtle" onClick={removeCoverImage} disabled={!mediaUploadEnabled}>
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
                    <Button appearance="secondary" onClick={addCustomTag}>
                      Add tag
                    </Button>
                  </div>

                  <div className={styles.tagChips}>
                    {values.tags.map((tag) => (
                      <span key={tag} className={styles.tagChip}>
                        {tag}
                        <Button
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
                    accept="image/*,application/pdf"
                    className="prompt-submit-attachments-input"
                    onChange={onSelectAttachments}
                    disabled={!mediaUploadEnabled}
                  />
                  <Button appearance="secondary" onClick={() => fileInputRef.current?.click()} disabled={!mediaUploadEnabled}>
                    Add files
                  </Button>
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
                          <Button appearance="subtle" size="small" onClick={() => removeAttachmentAt(index)} disabled={!mediaUploadEnabled}>
                            Remove
                          </Button>
                        </li>
                      ))}
                    </ul>
                  )}
                </div>
              </Field>
            </div>
          </DialogContent>
          <DialogActions>
            <Button appearance="secondary" onClick={() => props.onOpenChange(false)}>
              Cancel
            </Button>
            <Button appearance="primary" onClick={props.onSubmit} disabled={hasErrors}>
              {isEdit ? "Save" : "Submit"}
            </Button>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}
