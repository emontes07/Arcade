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
  Text,
} from "@fluentui/react-components";
import { PromptRecord } from "../../models/prompt";
import { getAppIcon } from "../../ui/appIcons";

type Props = {
  open: boolean;
  prompt: PromptRecord | null;
  onOpenChange: (open: boolean) => void;
  onCopy: (prompt: PromptRecord) => void | Promise<void>;
  onShare: (prompt: PromptRecord) => void | Promise<void>;
};

function formatDate(value: string): string {
  const parsed = new Date(value);
  if (Number.isNaN(parsed.getTime())) return "Unknown";
  return new Intl.DateTimeFormat(undefined, {
    month: "short",
    day: "numeric",
    year: "numeric",
  }).format(parsed);
}

export default function PromptDetailsDialog(props: Props) {
  if (!props.prompt) return null;

  const { prompt } = props;
  const updatedLabel = formatDate(prompt.updatedAt || prompt.createdAt);

  return (
    <Dialog
      open={props.open}
      onOpenChange={(_, data) => props.onOpenChange(data.open)}
    >
      <DialogSurface className="prompt-details-dialog">
        <DialogBody>
          <DialogTitle>
            <span className="prompt-details-title">
              <span className="prompt-app-icon" aria-hidden="true">
                {getAppIcon(prompt.app)}
              </span>
              <span className="prompt-details-title-text">{prompt.title}</span>
            </span>
          </DialogTitle>
          <DialogContent className="prompt-details-content">
            <div className="prompt-details-grid">
              <div className="prompt-details-main">
                <div className="prompt-details-metadata">
                  <Text as="span" size={200} className="prompt-details-meta-pill">
                    App: {prompt.app}
                  </Text>
                  <Text as="span" size={200} className="prompt-details-meta-pill">
                    Team: {prompt.team}
                  </Text>
                  <Text as="span" size={200} className="prompt-details-meta-pill">
                    Author: {prompt.author}
                  </Text>
                  <Text as="span" size={200} className="prompt-details-meta-pill">
                    Updated: {updatedLabel}
                  </Text>
                </div>

                <section className="prompt-details-section">
                  <Text weight="semibold" size={300} className="prompt-details-section-title">
                    Prompt
                  </Text>
                  <Text block className="prompt-details-copy">
                    {prompt.text}
                  </Text>
                </section>

                {!!prompt.examples?.length && (
                  <section className="prompt-details-section">
                    <Text weight="semibold" size={300} className="prompt-details-section-title">
                      Examples
                    </Text>
                    <div className="prompt-examples">
                      {prompt.examples.map((example, index) => (
                        <Text key={`${prompt.id}-example-${index}`} block className="prompt-example-item">
                          {example}
                        </Text>
                      ))}
                    </div>
                  </section>
                )}
              </div>

              <aside className="prompt-details-side">
                <section className="prompt-side-panel">
                  <Text weight="semibold" size={300} className="prompt-details-section-title">
                    Preview
                  </Text>
                  <div className="prompt-preview-placeholder" role="img" aria-label="Preview placeholder">
                    <Text size={200}>Preview image placeholder</Text>
                  </div>
                </section>

                <section className="prompt-side-panel">
                  <Text weight="semibold" size={300} className="prompt-details-section-title">
                    Actions
                  </Text>
                  <div className="prompt-inline-actions">
                    <Button appearance="secondary" onClick={() => props.onCopy(prompt)}>
                      Copy
                    </Button>
                    <Button appearance="primary" onClick={() => props.onShare(prompt)}>
                      Share
                    </Button>
                  </div>
                </section>

                <section className="prompt-side-panel">
                  <Text weight="semibold" size={300} className="prompt-details-section-title">
                    Attachments
                  </Text>
                  <div className="prompt-attachments-panel">
                    <Button appearance="secondary" onClick={() => undefined}>
                      Add attachment
                    </Button>
                    <div className="prompt-attachments-empty">
                      <Text size={200}>No attachments yet.</Text>
                    </div>
                  </div>
                </section>

                <section className="prompt-side-panel">
                  <Text weight="semibold" size={300} className="prompt-details-section-title">
                    Comments
                  </Text>
                  <div className="prompt-comments-placeholder">
                    <Text size={200}>Comments placeholder section (no backend yet).</Text>
                  </div>
                </section>
              </aside>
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
