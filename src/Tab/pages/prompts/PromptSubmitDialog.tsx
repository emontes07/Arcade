import * as React from "react";
import {
  Button,
  Dialog,
  DialogActions,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
  Field,
  Input,
  Text,
  Textarea,
} from "@fluentui/react-components";

type SubmitValues = {
  title: string;
  promptText: string;
  attachments: File[];
};

type Props = {
  open: boolean;
  values: SubmitValues;
  onOpenChange: (open: boolean) => void;
  onChange: (values: SubmitValues) => void;
  onSubmit: () => void;
};

export default function PromptSubmitDialog(props: Props) {
  const { values } = props;
  const fileInputRef = React.useRef<HTMLInputElement>(null);

  const hasErrors =
    !values.title.trim() ||
    !values.promptText.trim();

  function setField<K extends keyof SubmitValues>(key: K, value: SubmitValues[K]) {
    props.onChange({ ...values, [key]: value });
  }

  function formatBytes(size: number): string {
    if (!Number.isFinite(size) || size < 0) return "0 B";
    if (size < 1024) return `${size} B`;
    if (size < 1024 * 1024) return `${(size / 1024).toFixed(1)} KB`;
    return `${(size / (1024 * 1024)).toFixed(1)} MB`;
  }

  function onSelectAttachments(event: React.ChangeEvent<HTMLInputElement>) {
    const files = Array.from(event.target.files ?? []);
    event.target.value = "";
    if (files.length === 0) return;
    setField("attachments", [...values.attachments, ...files]);
  }

  function removeAttachmentAt(index: number) {
    setField(
      "attachments",
      values.attachments.filter((_, current) => current !== index)
    );
  }

  return (
    <Dialog open={props.open} onOpenChange={(_, data) => props.onOpenChange(data.open)}>
      <DialogSurface className="prompt-submit-dialog">
        <DialogBody>
          <DialogTitle>Submit your own prompt</DialogTitle>
          <DialogContent>
            <div className="prompt-submit-form">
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
              <Field label="Attachments (images/PDF)">
                <div className="prompt-submit-attachments">
                  <input
                    ref={fileInputRef}
                    type="file"
                    multiple
                    accept="image/*,application/pdf"
                    className="prompt-submit-attachments-input"
                    onChange={onSelectAttachments}
                  />
                  <Button appearance="secondary" onClick={() => fileInputRef.current?.click()}>
                    Add files
                  </Button>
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
          </DialogContent>
          <DialogActions>
            <Button appearance="secondary" onClick={() => props.onOpenChange(false)}>
              Cancel
            </Button>
            <Button appearance="primary" onClick={props.onSubmit} disabled={hasErrors}>
              Submit
            </Button>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}
