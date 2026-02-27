import * as React from "react";
import { Body1, Button } from "@fluentui/react-components";

type Props = {
  onClear: () => void;
};

export default function PromptEmptyState(props: Props) {
  return (
    <div className="prompt-empty-state">
      <Body1>No prompts match your current filters.</Body1>
      <Button appearance="subtle" onClick={props.onClear}>
        Clear filters
      </Button>
    </div>
  );
}
