import * as React from "react";
import UseCasesHubPage from "./UseCasesHubPage";
import SubmitUseCasePage from "./SubmitUseCasePage";
import ViewAllUseCasesPage from "./ViewAllUseCasesPage";
import MyUseCasesPage from "./MyUseCasesPage";
import UnderstandingUseCasesPage from "./UnderstandingUseCasesPage";
import { UseCaseRecord } from "../models/useCase";

type Dest = "hub" | "understanding" | "submit" | "mine" | "all";

export default function UseCasesPage(props?: { initialDest?: Dest }) {
  const [dest, setDest] = React.useState<Dest>(props?.initialDest ?? "hub");
  const [editingUseCase, setEditingUseCase] = React.useState<UseCaseRecord | null>(null);

  if (dest === "understanding") return <UnderstandingUseCasesPage onBack={() => setDest("hub")} />;
  if (dest === "submit")
    return (
      <SubmitUseCasePage
        mode={editingUseCase ? "edit" : "create"}
        initialRecord={editingUseCase}
        onBack={() => {
          setEditingUseCase(null);
          setDest("hub");
        }}
        onSaved={() => {
          if (editingUseCase) {
            setEditingUseCase(null);
            setDest("mine");
            return;
          }
          setDest("hub");
        }}
      />
    );
  if (dest === "mine")
    return (
      <MyUseCasesPage
        onBack={() => setDest("hub")}
        onEdit={(useCase) => {
          setEditingUseCase(useCase);
          setDest("submit");
        }}
      />
    );
  if (dest === "all") return <ViewAllUseCasesPage onBack={() => setDest("hub")} />;

  return <UseCasesHubPage onGo={(d) => setDest(d)} />;
}
