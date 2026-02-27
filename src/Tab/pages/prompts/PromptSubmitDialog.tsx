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
  app: string;
  team: string;
  text: string;
  author: string;
  tags: string;
  examples: string;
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
    !values.app.trim() ||
    !values.team.trim() ||
    !values.text.trim() ||
    !values.author.trim();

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
              <Field label="App" required>
                <Input value={values.app} onChange={(_, data) => setField("app", data.value)} />
              </Field>
              <Field label="Team" required>
                <Input value={values.team} onChange={(_, data) => setField("team", data.value)} />
              </Field>
              <Field label="Prompt text" required>
                <Textarea
                  value={values.text}
                  onChange={(_, data) => setField("text", data.value)}
                  resize="vertical"
                />
              </Field>
              <Field label="Author" required>
                <Input value={values.author} onChange={(_, data) => setField("author", data.value)} />
              </Field>
              <Field label="Tags (comma separated)">
                <Input value={values.tags} onChange={(_, data) => setField("tags", data.value)} />
              </Field>
              <Field label="Examples (one per line)">
                <Textarea
                  value={values.examples}
                  onChange={(_, data) => setField("examples", data.value)}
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
