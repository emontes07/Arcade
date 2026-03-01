import * as React from "react";
import UseCasesHubPage from "./UseCasesHubPage";
import SubmitUseCasePage from "./SubmitUseCasePage";
import ViewAllUseCasesPage from "./ViewAllUseCasesPage";
import MyUseCasesPage from "./MyUseCasesPage";
import UnderstandingUseCasesPage from "./UnderstandingUseCasesPage";

type Dest = "hub" | "understanding" | "submit" | "mine" | "all";

export default function UseCasesPage() {
  const [dest, setDest] = React.useState<Dest>("hub");

  if (dest === "understanding") return <UnderstandingUseCasesPage onBack={() => setDest("hub")} />;
  if (dest === "submit") return <SubmitUseCasePage onBack={() => setDest("hub")} />;
  if (dest === "mine") return <MyUseCasesPage onBack={() => setDest("hub")} />;
  if (dest === "all") return <ViewAllUseCasesPage onBack={() => setDest("hub")} />;

  return <UseCasesHubPage onGo={(d) => setDest(d)} />;
}
