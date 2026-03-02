import * as React from "react";
import {
  Body1,
  Button,
  Card,
  Field,
  Input,
  MessageBar,
  MessageBarBody,
  Spinner,
  Textarea,
  Title1,
  makeStyles,
} from "@fluentui/react-components";
import { setCachedAppSettings } from "../data/adminSettings";
import { useAppSettings } from "../hooks/useAppSettings";

type AdminPageProps = {
  isAdmin: boolean;
  currentUserUpn: string;
  currentUserName: string;
};

const useStyles = makeStyles({
  root: {
    display: "grid",
    gap: "14px",
  },
  section: {
    display: "grid",
    gap: "10px",
    padding: "14px",
    borderRadius: "12px",
  },
  actions: {
    display: "flex",
    gap: "8px",
    flexWrap: "wrap",
  },
  status: {
    width: "min(560px, calc(100vw - 40px))",
  },
});

function toLines(value: string[]): string {
  return (value || []).join("\n");
}

function fromLines(value: string): string[] {
  return value
    .split(/\r?\n/)
    .map((item) => item.trim())
    .filter(Boolean);
}

export default function AdminPage(props: AdminPageProps) {
  const styles = useStyles();
  const { settings, isLoading, reload } = useAppSettings();
  const [defaultPromptImageUrl, setDefaultPromptImageUrl] = React.useState("");
  const [defaultAgentImageUrl, setDefaultAgentImageUrl] = React.useState("");
  const [departmentsText, setDepartmentsText] = React.useState("");
  const [appsText, setAppsText] = React.useState("");
  const [savingSection, setSavingSection] = React.useState<string | null>(null);
  const [statusMessage, setStatusMessage] = React.useState<string | null>(null);
  const [statusIntent, setStatusIntent] = React.useState<"success" | "error">("success");

  React.useEffect(() => {
    setDefaultPromptImageUrl(settings.defaultPromptImageUrl);
    setDefaultAgentImageUrl(settings.defaultAgentImageUrl);
    setDepartmentsText(toLines(settings.departments));
    setAppsText(toLines(settings.apps));
  }, [settings]);

  React.useEffect(() => {
    if (!statusMessage) return;
    const timer = window.setTimeout(() => setStatusMessage(null), 3200);
    return () => window.clearTimeout(timer);
  }, [statusMessage]);

  async function saveSetting(key: string, value: string | string[]) {
    try {
      const response = await fetch("/api/admin/settings", {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "x-user-upn": props.currentUserUpn,
          "x-user-name": props.currentUserName,
        },
        body: JSON.stringify({ key, value }),
      });
      const payload = (await response.json().catch(() => null)) as
        | { error?: string }
        | Record<string, unknown>
        | null;
      if (!response.ok) {
        const message =
          payload && typeof payload === "object" && typeof payload.error === "string"
            ? payload.error
            : "Could not save settings.";
        setStatusIntent("error");
        setStatusMessage(message);
        return;
      }

      if (payload && typeof payload === "object" && !Array.isArray(payload)) {
        setCachedAppSettings(payload);
      }
      await reload();
      setStatusIntent("success");
      setStatusMessage("Settings saved.");
    } catch {
      setStatusIntent("error");
      setStatusMessage("Could not save settings.");
    }
  }

  async function saveDefaultImages() {
    setSavingSection("default-images");
    try {
      await saveSetting("defaultPromptImageUrl", defaultPromptImageUrl);
      await saveSetting("defaultAgentImageUrl", defaultAgentImageUrl);
    } finally {
      setSavingSection(null);
    }
  }

  if (!props.isAdmin) {
    return (
      <div className={styles.root}>
        <Title1 style={{ display: "block", marginBottom: 6 }}>Admin</Title1>
        <Body1>Access denied. You do not have permission to view this page.</Body1>
      </div>
    );
  }

  return (
    <div className={styles.root}>
      <div>
        <Title1 style={{ display: "block", marginBottom: 6 }}>Admin Settings</Title1>
        <Body1 style={{ display: "block", marginBottom: 0 }}>
          Configure defaults for images and taxonomy used across Adoption Arcade.
        </Body1>
      </div>

      {isLoading && <Spinner label="Loading settings..." />}

      <Card className={styles.section}>
        <Field label="Default prompt image URL">
          <Input
            value={defaultPromptImageUrl}
            onChange={(_, data) => setDefaultPromptImageUrl(data.value)}
            placeholder="/prompt-default.png"
          />
        </Field>
        <Field label="Default agent image URL">
          <Input
            value={defaultAgentImageUrl}
            onChange={(_, data) => setDefaultAgentImageUrl(data.value)}
            placeholder="/default-agent.jpg"
          />
        </Field>
        <div className={styles.actions}>
          <Button
            appearance="primary"
            disabled={savingSection === "default-images"}
            onClick={saveDefaultImages}
          >
            {savingSection === "default-images" ? "Saving..." : "Save Default Images"}
          </Button>
        </div>
      </Card>

      <Card className={styles.section}>
        <Field label="Departments (one per line)">
          <Textarea
            value={departmentsText}
            onChange={(_, data) => setDepartmentsText(data.value)}
            resize="vertical"
          />
        </Field>
        <div className={styles.actions}>
          <Button
            appearance="primary"
            disabled={savingSection === "departments"}
            onClick={async () => {
              setSavingSection("departments");
              await saveSetting("departments", fromLines(departmentsText));
              setSavingSection(null);
            }}
          >
            {savingSection === "departments" ? "Saving..." : "Save Departments"}
          </Button>
        </div>
      </Card>

      <Card className={styles.section}>
        <Field label="Apps (one per line)">
          <Textarea
            value={appsText}
            onChange={(_, data) => setAppsText(data.value)}
            resize="vertical"
          />
        </Field>
        <div className={styles.actions}>
          <Button
            appearance="primary"
            disabled={savingSection === "apps"}
            onClick={async () => {
              setSavingSection("apps");
              await saveSetting("apps", fromLines(appsText));
              setSavingSection(null);
            }}
          >
            {savingSection === "apps" ? "Saving..." : "Save Apps"}
          </Button>
        </div>
      </Card>

      {statusMessage && (
        <div className={styles.status} role="status" aria-live="polite">
          <MessageBar intent={statusIntent}>
            <MessageBarBody>{statusMessage}</MessageBarBody>
          </MessageBar>
        </div>
      )}
    </div>
  );
}
