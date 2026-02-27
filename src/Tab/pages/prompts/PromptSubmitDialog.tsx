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
  Textarea,
} from "@fluentui/react-components";

type SubmitValues = {
  title: string;
  promptText: string;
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

  const hasErrors =
    !values.title.trim() ||
    !values.promptText.trim();

  function setField<K extends keyof SubmitValues>(key: K, value: SubmitValues[K]) {
    props.onChange({ ...values, [key]: value });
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
