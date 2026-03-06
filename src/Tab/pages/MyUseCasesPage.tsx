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
type ProviderMode = "local" | "sharepoint" | "unknown";
type ApiErrorPayload = { error?: string };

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

function normalizeProviderMode(value: string | null): ProviderMode {
  const normalized = (value || "").trim().toLowerCase();
  if (normalized === "local" || normalized === "sharepoint") return normalized;
  return "unknown";
}

export default function MyUseCasesPage(props: { onBack: () => void; onEdit: (useCase: UseCaseRecord) => void }) {
  const styles = useStyles();
  const currentUser = useCurrentUser();
  const [items, setItems] = React.useState<UseCaseRecord[]>([]);
  const [selected, setSelected] = React.useState<UseCaseRecord | null>(null);
  const [deleteTarget, setDeleteTarget] = React.useState<UseCaseRecord | null>(null);
  const [statusMessage, setStatusMessage] = React.useState<string | null>(null);
  const [statusIntent, setStatusIntent] = React.useState<"success" | "error">("success");
  const [providerMode, setProviderMode] = React.useState<ProviderMode>("unknown");

  const loadUseCasesFromApi = React.useCallback(async () => {
    const response = await fetch("/api/usecases");
    const headerMode = normalizeProviderMode(response.headers.get("x-data-provider"));
    if (headerMode !== "unknown" && headerMode !== providerMode) {
      setProviderMode(headerMode);
    }

    const payload = (await response.json().catch(() => null)) as UseCaseRecord[] | ApiErrorPayload | null;
    if (!response.ok) {
      const message = payload && !Array.isArray(payload) && typeof payload.error === "string"
        ? payload.error
        : "Could not load use cases.";
      throw new Error(message);
    }
    setItems(Array.isArray(payload) ? payload : []);
  }, [providerMode]);

  React.useEffect(() => {
    let cancelled = false;

    async function detectProviderMode() {
      try {
        const configResponse = await fetch("/api/config");
        let mode: ProviderMode = "unknown";
        if (configResponse.ok) {
          const payload = (await configResponse.json().catch(() => null)) as { dataProvider?: string } | null;
          mode = normalizeProviderMode(payload?.dataProvider ?? null);
        }
        if (mode === "unknown") {
          const probe = await fetch("/api/usecases");
          mode = normalizeProviderMode(probe.headers.get("x-data-provider"));
        }
        if (!cancelled) {
          setProviderMode(mode === "unknown" ? "local" : mode);
        }
      } catch {
        if (!cancelled) setProviderMode("local");
      }
    }

    void detectProviderMode();
    return () => {
      cancelled = true;
    };
  }, []);

  React.useEffect(() => {
    if (providerMode === "unknown") {
      setItems([]);
      return;
    }

    if (providerMode === "sharepoint") {
      void loadUseCasesFromApi().catch((error) => {
        setStatusMessage(error instanceof Error ? error.message : "Could not load use cases.");
        setStatusIntent("error");
      });
      return;
    }

    setItems(getAllUseCases());
    return subscribeUseCases(() => setItems(getAllUseCases()));
  }, [providerMode, loadUseCasesFromApi]);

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

  async function onConfirmDelete() {
    if (!deleteTarget) return;

    if (providerMode === "sharepoint") {
      try {
        const response = await fetch(`/api/usecases/${encodeURIComponent(deleteTarget.id)}`, {
          method: "DELETE",
        });
        const headerMode = normalizeProviderMode(response.headers.get("x-data-provider"));
        if (headerMode !== "unknown" && headerMode !== providerMode) {
          setProviderMode(headerMode);
        }
        const payload = (await response.json().catch(() => null)) as { error?: string } | null;
        if (!response.ok) {
          setStatusMessage(payload?.error || "Could not delete this use case.");
          setStatusIntent("error");
          setDeleteTarget(null);
          return;
        }

        setItems((current) => current.filter((item) => item.id !== deleteTarget.id));
        setStatusMessage("Use case deleted.");
        setStatusIntent("success");
        setSelected((current) => (current?.id === deleteTarget.id ? null : current));
        setDeleteTarget(null);
        return;
      } catch {
        setStatusMessage("Could not delete this use case.");
        setStatusIntent("error");
        setDeleteTarget(null);
        return;
      }
    }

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
