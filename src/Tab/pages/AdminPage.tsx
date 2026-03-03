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
  Text,
  Textarea,
  Title1,
  makeStyles,
} from "@fluentui/react-components";
import { setCachedAppSettings } from "../data/adminSettings";
import { useAppSettings } from "../hooks/useAppSettings";
import { getDefaultAppIconMap } from "../ui/appIcons";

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
  iconMappingGrid: {
    display: "grid",
    gap: "8px",
  },
  iconMappingRow: {
    display: "grid",
    gridTemplateColumns: "1fr minmax(260px, 420px)",
    gap: "10px",
    alignItems: "center",
    "@media (max-width: 740px)": {
      gridTemplateColumns: "1fr",
    },
  },
  status: {
    width: "min(560px, calc(100vw - 40px))",
  },
});

const BUILT_IN_ICON_KEYS = new Set<string>([
  "generic",
  "teams",
  "outlook",
  "sharepoint",
  "word",
  "excel",
  "powerpoint",
  "onenote",
  "copilot",
]);

function toLines(value: string[]): string {
  return (value || []).join("\n");
}

function fromLines(value: string): string[] {
  return value
    .split(/\r?\n/)
    .map((item) => item.trim())
    .filter(Boolean);
}

function normalizeIconMapForApps(
  appIcons: Record<string, string>,
  apps: string[]
): Record<string, string> {
  const defaults = getDefaultAppIconMap();
  const next: Record<string, string> = {};
  for (const app of apps) {
    const appName = app.trim();
    if (!appName) continue;
    next[appName] = normalizeIconSettingValue(appIcons[appName] || defaults[appName] || "generic");
  }
  return next;
}

function normalizeIconSettingValue(value: string): string {
  const raw = (value || "").trim();
  if (!raw) return "";
  const maybeBuiltIn = raw.toLowerCase();
  if (BUILT_IN_ICON_KEYS.has(maybeBuiltIn)) {
    return maybeBuiltIn;
  }
  return raw;
}

function clearAdoptionArcadeLocalCache(): void {
  if (typeof window === "undefined" || !window.localStorage) return;
  const storage = window.localStorage;
  const keysToRemove: string[] = [];

  for (let i = 0; i < storage.length; i += 1) {
    const key = storage.key(i);
    if (!key) continue;
    if (key.startsWith("adoptionArcade.")) {
      keysToRemove.push(key);
    }
  }

  if (!keysToRemove.includes("adoptionArcade.prompts.filters.v1")) {
    keysToRemove.push("adoptionArcade.prompts.filters.v1");
  }

  keysToRemove.forEach((key) => storage.removeItem(key));
}

export default function AdminPage(props: AdminPageProps) {
  const styles = useStyles();
  const { settings, isLoading, reload } = useAppSettings();
  const [defaultPromptImageUrl, setDefaultPromptImageUrl] = React.useState("");
  const [defaultAgentImageUrl, setDefaultAgentImageUrl] = React.useState("");
  const [departmentsText, setDepartmentsText] = React.useState("");
  const [appsText, setAppsText] = React.useState("");
  const [appIcons, setAppIcons] = React.useState<Record<string, string>>({});
  const [savingSection, setSavingSection] = React.useState<string | null>(null);
  const [statusMessage, setStatusMessage] = React.useState<string | null>(null);
  const [statusIntent, setStatusIntent] = React.useState<"success" | "error">("success");
  const [meResolved, setMeResolved] = React.useState(false);
  const [isAdminUser, setIsAdminUser] = React.useState(props.isAdmin);

  React.useEffect(() => {
    let isActive = true;

    async function loadMe() {
      try {
        const response = await fetch("/api/me", {
          headers: {
            "x-user-upn": props.currentUserUpn,
            "x-user-name": props.currentUserName,
          },
        });
        if (!response.ok) {
          if (isActive) setIsAdminUser(false);
          return;
        }

        const payload = (await response.json().catch(() => null)) as { isAdmin?: unknown } | null;
        if (isActive) {
          setIsAdminUser(payload?.isAdmin === true);
        }
      } catch {
        if (isActive) setIsAdminUser(false);
      } finally {
        if (isActive) setMeResolved(true);
      }
    }

    void loadMe();
    return () => {
      isActive = false;
    };
  }, [props.currentUserName, props.currentUserUpn]);

  React.useEffect(() => {
    setDefaultPromptImageUrl(settings.defaultPromptImageUrl);
    setDefaultAgentImageUrl(settings.defaultAgentImageUrl);
    setDepartmentsText(toLines(settings.departments));
    setAppsText(toLines(settings.apps));
    setAppIcons(normalizeIconMapForApps(settings.appIcons || {}, settings.apps || []));
  }, [settings]);

  React.useEffect(() => {
    if (!isAdminUser) return;
    let isActive = true;

    async function loadAdminSettings() {
      try {
        const response = await fetch("/api/admin/settings", {
          headers: {
            "x-user-upn": props.currentUserUpn,
            "x-user-name": props.currentUserName,
          },
        });
        if (!response.ok) return;
        const payload = (await response.json().catch(() => null)) as Record<string, unknown> | null;
        if (!isActive || !payload) return;
        setCachedAppSettings(payload);
        await reload();
      } catch {
        // Keep fallback values from /api/settings.
      }
    }

    void loadAdminSettings();
    return () => {
      isActive = false;
    };
  }, [isAdminUser, props.currentUserName, props.currentUserUpn, reload]);

  React.useEffect(() => {
    if (!statusMessage) return;
    const timer = window.setTimeout(() => setStatusMessage(null), 3200);
    return () => window.clearTimeout(timer);
  }, [statusMessage]);

  const appRows = React.useMemo(() => {
    const fromInput = fromLines(appsText);
    return fromInput.length > 0 ? fromInput : settings.apps;
  }, [appsText, settings.apps]);

  React.useEffect(() => {
    setAppIcons((current) => normalizeIconMapForApps(current, appRows));
  }, [appRows]);

  async function saveSettings(patch: Record<string, unknown>) {
    try {
      const response = await fetch("/api/admin/settings", {
        method: "PUT",
        headers: {
          "Content-Type": "application/json",
          "x-user-upn": props.currentUserUpn,
          "x-user-name": props.currentUserName,
        },
        body: JSON.stringify(patch),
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
      await saveSettings({
        defaultPromptImageUrl,
        defaultAgentImageUrl,
      });
    } finally {
      setSavingSection(null);
    }
  }

  function onClearLocalCache() {
    clearAdoptionArcadeLocalCache();
    setStatusIntent("success");
    setStatusMessage("Local cache cleared. Reloading...");
    window.setTimeout(() => {
      window.location.reload();
    }, 500);
  }

  if (!meResolved || isLoading) {
    return <Spinner label="Loading settings..." />;
  }

  if (!isAdminUser) {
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
              await saveSettings({ departments: fromLines(departmentsText) });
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
              await saveSettings({ apps: fromLines(appsText) });
              setSavingSection(null);
            }}
          >
            {savingSection === "apps" ? "Saving..." : "Save Apps"}
          </Button>
        </div>
      </Card>

      <Card className={styles.section}>
        <Field label="App icons">
          <Text size={200}>
            For each app, set either a built-in icon key (`generic`, `teams`, `outlook`, `sharepoint`,
            `word`, `excel`, `powerpoint`, `onenote`, `copilot`) or an image URL/path.
          </Text>
          <div className={styles.iconMappingGrid}>
            {appRows.map((app) => {
              const selectedIcon = appIcons[app] || "generic";
              return (
                <div key={app} className={styles.iconMappingRow}>
                  <Text>{app}</Text>
                  <Input
                    value={selectedIcon}
                    onChange={(_, data) => {
                      setAppIcons((current) => ({
                        ...current,
                        [app]: normalizeIconSettingValue(data.value),
                      }));
                    }}
                    placeholder="generic or /assets/word.png"
                  />
                </div>
              );
            })}
          </div>
        </Field>
        <div className={styles.actions}>
          <Button
            appearance="primary"
            disabled={savingSection === "app-icons"}
            onClick={async () => {
              setSavingSection("app-icons");
              await saveSettings({
                appIcons: normalizeIconMapForApps(appIcons, appRows),
              });
              setSavingSection(null);
            }}
          >
            {savingSection === "app-icons" ? "Saving..." : "Save App Icons"}
          </Button>
        </div>
      </Card>

      <Card className={styles.section}>
        <Title1 style={{ fontSize: "20px", lineHeight: "28px", margin: 0 }}>Troubleshooting</Title1>
        <Body1>
          Clears only Adoption Arcade cached data in this browser. Safe to run if you see stale
          prompts after switching providers.
        </Body1>
        <div className={styles.actions}>
          <Button appearance="secondary" onClick={onClearLocalCache}>
            Clear local cache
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
