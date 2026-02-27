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
  Field,
  Text,
  Textarea,
} from "@fluentui/react-components";
import { PromptRecord } from "../../models/prompt";

type Props = {
  open: boolean;
  prompt: PromptRecord | null;
  resultMessage: string;
  onOpenChange: (open: boolean) => void;
  onCopy: (prompt: PromptRecord) => void;
  onRun: (prompt: PromptRecord) => void;
};

export default function PromptDetailsDialog(props: Props) {
  if (!props.prompt) return null;

  const { prompt } = props;

  return (
    <Dialog
      open={props.open}
      onOpenChange={(_, data) => props.onOpenChange(data.open)}
    >
      <DialogSurface className="prompt-details-dialog">
        <DialogBody>
          <DialogTitle>{prompt.title}</DialogTitle>
          <DialogContent>
            <div className="prompt-details-grid">
              <div>
                <Text block>
                  {prompt.app} • {prompt.team} • by {prompt.author}
                </Text>
                <Text block className="prompt-details-copy" style={{ marginTop: 12 }}>
                  {prompt.text}
                </Text>

                {!!prompt.examples?.length && (
                  <div style={{ marginTop: 12 }}>
                    <Text weight="semibold">Examples</Text>
                    <div className="prompt-examples">
                      {prompt.examples.map((example, index) => (
                        <Text key={`${prompt.id}-example-${index}`} block className="prompt-example-item">
                          {example}
                        </Text>
                      ))}
                    </div>
                  </div>
                )}
              </div>

              <div>
                <Field label="Run prompt">
                  <Textarea value={prompt.text} readOnly resize="vertical" />
                </Field>
                <div className="prompt-inline-actions">
                  <Button appearance="primary" onClick={() => props.onRun(prompt)}>
                    Run
                  </Button>
                  <Button appearance="secondary" onClick={() => props.onCopy(prompt)}>
                    Copy
                  </Button>
                </div>
                <div className="runner-result" role="status" aria-live="polite">
                  {props.resultMessage}
                </div>
              </div>
            </div>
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
