import * as React from "react";
import { Body1, Button, makeStyles, Title2 } from "@fluentui/react-components";
import { getAllUseCases, subscribeUseCases } from "../data/useCasesStore";
import { UseCaseRecord } from "../models/useCase";
import { useCurrentUser } from "../hooks/useCurrentUser";
import UseCaseCard from "./usecases/UseCaseCard";
import UseCaseDetailsDialog from "./usecases/UseCaseDetailsDialog";

const useStyles = makeStyles({
  root: {
    display: "grid",
    gap: "14px",
  },
  header: {
    display: "flex",
    justifyContent: "space-between",
    alignItems: "flex-start",
    gap: "12px",
  },
  headerText: {
    display: "grid",
    gap: "4px",
    minWidth: 0,
  },
  list: {
    display: "grid",
    gap: "12px",
  },
});

function normalizeUpn(upn: string): string {
  return (upn || "").trim().toLowerCase();
}

export default function MyUseCasesPage(props: { onBack: () => void }) {
  const styles = useStyles();
  const currentUser = useCurrentUser();
  const [items, setItems] = React.useState<UseCaseRecord[]>(() => getAllUseCases());
  const [selected, setSelected] = React.useState<UseCaseRecord | null>(null);

  React.useEffect(() => {
    setItems(getAllUseCases());
    return subscribeUseCases(() => setItems(getAllUseCases()));
  }, []);

  const mine = React.useMemo(() => {
    const currentUpn = normalizeUpn(currentUser.upn);
    return items.filter((item) => normalizeUpn(item.createdByUpn) === currentUpn);
  }, [items, currentUser.upn]);

  React.useEffect(() => {
    if (!selected) return;
    const refreshed = mine.find((item) => item.id === selected.id) || null;
    if (!refreshed) {
      setSelected(null);
      return;
    }
    if (refreshed !== selected) {
      setSelected(refreshed);
    }
  }, [mine, selected]);

  return (
    <div className={styles.root}>
      <div className={styles.header}>
        <div className={styles.headerText}>
          <Title2 style={{ margin: 0 }}>
            My Use Cases
          </Title2>
          <Body1 style={{ margin: 0 }}>
            Use cases submitted by your account.
          </Body1>
        </div>
        <Button appearance="secondary" onClick={props.onBack}>
          Back
        </Button>
      </div>

      <div className={styles.list}>
        {mine.length === 0 ? (
          <Body1>No submissions yet.</Body1>
        ) : (
          mine.map((useCase) => (
            <UseCaseCard key={useCase.id} useCase={useCase} onDetails={setSelected} />
          ))
        )}
      </div>

      <UseCaseDetailsDialog
        open={!!selected}
        useCase={selected}
        onOpenChange={(open) => {
          if (!open) setSelected(null);
        }}
      />
    </div>
  );
}
