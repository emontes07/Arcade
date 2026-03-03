import * as React from "react";
import {
  AppsRegular,
  BookOpenRegular,
  BrainCircuitRegular,
  DocumentTextRegular,
  MailRegular,
  PeopleTeamRegular,
} from "@fluentui/react-icons";

export type AppIconKey =
  | "generic"
  | "teams"
  | "outlook"
  | "sharepoint"
  | "word"
  | "excel"
  | "powerpoint"
  | "onenote"
  | "copilot";

type AppIconOption = {
  key: AppIconKey;
  label: string;
};

export const APP_ICON_OPTIONS: AppIconOption[] = [
  { key: "generic", label: "Generic" },
  { key: "teams", label: "Teams" },
  { key: "outlook", label: "Outlook" },
  { key: "sharepoint", label: "SharePoint" },
  { key: "word", label: "Word" },
  { key: "excel", label: "Excel" },
  { key: "powerpoint", label: "PowerPoint" },
  { key: "onenote", label: "OneNote" },
  { key: "copilot", label: "Copilot" },
];

const ICON_BY_KEY: Record<AppIconKey, React.ReactNode> = {
  generic: <AppsRegular />,
  teams: <PeopleTeamRegular />,
  outlook: <MailRegular />,
  sharepoint: <DocumentTextRegular />,
  word: <DocumentTextRegular />,
  excel: <DocumentTextRegular />,
  powerpoint: <DocumentTextRegular />,
  onenote: <BookOpenRegular />,
  copilot: <BrainCircuitRegular />,
};

const DEFAULT_ICON_KEY_BY_APP: Record<string, AppIconKey> = {
  general: "generic",
  teams: "teams",
  outlook: "outlook",
  sharepoint: "sharepoint",
  word: "word",
  excel: "excel",
  powerpoint: "powerpoint",
  onenote: "onenote",
  copilot: "copilot",
};
const BUILT_IN_ICON_KEYS = new Set<AppIconKey>([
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

const IMAGE_ICON_STYLE: React.CSSProperties = {
  width: 20,
  height: 20,
  borderRadius: 4,
  objectFit: "cover",
  flexShrink: 0,
};

function normalizeAppName(value: string): string {
  return (value || "").trim().toLowerCase();
}

function isAppIconKey(value: string): value is AppIconKey {
  return BUILT_IN_ICON_KEYS.has(value as AppIconKey);
}

function resolveConfiguredIconValue(appName: string, appIcons?: Record<string, string>): string {
  const normalizedApp = normalizeAppName(appName);
  if (!normalizedApp || !appIcons) return "";

  for (const [candidateName, iconValueRaw] of Object.entries(appIcons)) {
    if (normalizeAppName(candidateName) !== normalizedApp) continue;
    return (iconValueRaw || "").trim();
  }

  return "";
}

function AppIconImage(props: { src: string; appName: string }) {
  const [failed, setFailed] = React.useState(false);
  if (failed) return ICON_BY_KEY.generic;

  return (
    <img
      src={props.src}
      alt={`${props.appName} icon`}
      style={IMAGE_ICON_STYLE}
      loading="lazy"
      onError={() => setFailed(true)}
    />
  );
}

export function resolveAppIconKey(appName: string, appIcons?: Record<string, string>): AppIconKey {
  const configured = resolveConfiguredIconValue(appName, appIcons);
  const configuredKey = configured.toLowerCase();
  if (isAppIconKey(configuredKey)) {
    return configuredKey;
  }

  const normalizedApp = normalizeAppName(appName);
  return DEFAULT_ICON_KEY_BY_APP[normalizedApp] || "generic";
}

export function getAppIconByKey(iconKey: string | undefined): React.ReactNode {
  const normalized = (iconKey || "").trim().toLowerCase();
  if (isAppIconKey(normalized)) {
    return ICON_BY_KEY[normalized];
  }
  return ICON_BY_KEY.generic;
}

export function getAppIcon(appName: string, appIcons?: Record<string, string>): React.ReactNode {
  const configured = resolveConfiguredIconValue(appName, appIcons);
  const configuredKey = configured.toLowerCase();
  if (configured && !isAppIconKey(configuredKey)) {
    return <AppIconImage src={configured} appName={appName} />;
  }

  return getAppIconByKey(resolveAppIconKey(appName, appIcons));
}

export function getDefaultAppIconMap(): Record<string, string> {
  return {
    General: "generic",
    Teams: "teams",
    Outlook: "outlook",
    SharePoint: "sharepoint",
    Word: "word",
    Excel: "excel",
    PowerPoint: "powerpoint",
    OneNote: "onenote",
    Copilot: "copilot",
  };
}
