import * as React from "react";
import {
  Body1,
  Button,
  Dialog,
  DialogActions,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
  MessageBar,
  MessageBarBody,
  makeStyles,
  Title2,
} from "@fluentui/react-components";
import { deleteUseCase, getAllUseCases, subscribeUseCases } from "../data/useCasesStore";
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

export default function MyUseCasesPage(props: { onBack: () => void; onEdit: (useCase: UseCaseRecord) => void }) {
  const styles = useStyles();
  const currentUser = useCurrentUser();
  const [items, setItems] = React.useState<UseCaseRecord[]>(() => getAllUseCases());
  const [selected, setSelected] = React.useState<UseCaseRecord | null>(null);
  const [deleteTarget, setDeleteTarget] = React.useState<UseCaseRecord | null>(null);
  const [statusMessage, setStatusMessage] = React.useState<string | null>(null);
  const [statusIntent, setStatusIntent] = React.useState<"success" | "error">("success");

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

  React.useEffect(() => {
    if (!statusMessage) return;
    const timeoutId = window.setTimeout(() => setStatusMessage(null), 2200);
    return () => window.clearTimeout(timeoutId);
  }, [statusMessage]);

  function onConfirmDelete() {
    if (!deleteTarget) return;
    const deleted = deleteUseCase(deleteTarget.id);
    if (!deleted) {
      setStatusMessage("Could not delete this use case.");
      setStatusIntent("error");
      setDeleteTarget(null);
      return;
    }
    setStatusMessage("Use case deleted.");
    setStatusIntent("success");
    setSelected((current) => (current?.id === deleteTarget.id ? null : current));
    setDeleteTarget(null);
  }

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
            <UseCaseCard
              key={useCase.id}
              useCase={useCase}
              onEdit={props.onEdit}
              onDelete={setDeleteTarget}
              onDetails={setSelected}
            />
          ))
        )}
      </div>

      <UseCaseDetailsDialog
        open={!!selected}
        useCase={selected}
        onOpenChange={(open) => {
          if (!open) setSelected(null);
        }}
        onEditRequest={props.onEdit}
        currentUserUpn={currentUser.upn}
        currentUserName={currentUser.name}
      />

      <Dialog open={!!deleteTarget} onOpenChange={(_, data) => !data.open && setDeleteTarget(null)}>
        <DialogSurface>
          <DialogBody>
            <DialogTitle>Delete use case?</DialogTitle>
            <DialogContent>
              <Body1>
                This will permanently remove <b>{deleteTarget?.useCaseName || "this use case"}</b>.
              </Body1>
            </DialogContent>
            <DialogActions>
              <Button appearance="secondary" onClick={() => setDeleteTarget(null)}>
                Cancel
              </Button>
              <Button appearance="primary" onClick={onConfirmDelete}>
                Delete
              </Button>
            </DialogActions>
          </DialogBody>
        </DialogSurface>
      </Dialog>

      {statusMessage && (
        <MessageBar intent={statusIntent}>
          <MessageBarBody>{statusMessage}</MessageBarBody>
        </MessageBar>
      )}
    </div>
  );
}
