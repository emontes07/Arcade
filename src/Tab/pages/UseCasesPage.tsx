import * as React from "react";
import UseCasesHubPage from "./UseCasesHubPage";
import SubmitUseCasePage from "./SubmitUseCasePage";
import ViewAllUseCasesPage from "./ViewAllUseCasesPage";
import MyUseCasesPage from "./MyUseCasesPage";
import { Body1, Title2 } from "@fluentui/react-components";

type Dest = "hub" | "understanding" | "submit" | "mine" | "all";

export default function UseCasesPage() {
  const [dest, setDest] = React.useState<Dest>("hub");

  if (dest === "submit") return <SubmitUseCasePage onBack={() => setDest("hub")} />;
  if (dest === "mine") return <MyUseCasesPage onBack={() => setDest("hub")} />;
  if (dest === "all") return <ViewAllUseCasesPage onBack={() => setDest("hub")} />;

  if (dest === "understanding") {
    return (
      <div style={{ display: "grid", gap: 12 }}>
        <div style={{ display: "flex", justifyContent: "space-between" }}>
          <div>
            <Title2>Understanding Use Cases</Title2>
            <Body1>Guidance, patterns, and what’s coming next.</Body1>
          </div>
          <button onClick={() => setDest("hub")}>Back</button>
        </div>
        <Body1>
          (MVP text goes here — we’ll flesh this out after the list pages.)
        </Body1>
      </div>
    );
  }

  return <UseCasesHubPage onGo={(d) => setDest(d)} />;
}
