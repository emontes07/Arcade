export type AppIconName =
  | "apps"
  | "book"
  | "chat"
  | "clipboard"
  | "document"
  | "folder"
  | "mail"
  | "wrench";

export type AppCatalogEntry = {
  label: string;
  iconName: AppIconName;
};

export const APP_CATALOG = {
  general: { label: "General", iconName: "apps" },
  excel: { label: "Excel", iconName: "document" },
  helpdesk: { label: "IT Helpdesk", iconName: "wrench" },
  microsoft365: { label: "Microsoft 365", iconName: "apps" },
  onedrive: { label: "OneDrive", iconName: "folder" },
  onenote: { label: "OneNote", iconName: "book" },
  outlook: { label: "Outlook", iconName: "mail" },
  planner: { label: "Planner", iconName: "clipboard" },
  powerpoint: { label: "PowerPoint", iconName: "document" },
  sharepoint: { label: "SharePoint", iconName: "folder" },
  teams: { label: "Teams", iconName: "chat" },
  word: { label: "Word", iconName: "document" },
} as const satisfies Record<string, AppCatalogEntry>;

export type AppKey = keyof typeof APP_CATALOG;

const APP_ALIASES: Record<string, AppKey> = {
  excel: "excel",
  ithelpdesk: "helpdesk",
  itsupport: "helpdesk",
  mail: "outlook",
  microsoftteams: "teams",
  ms365: "microsoft365",
  msoffice: "microsoft365",
  msteams: "teams",
  office365: "microsoft365",
  onedrive: "onedrive",
  onenote: "onenote",
  outlook: "outlook",
  planner: "planner",
  powerpoint: "powerpoint",
  servicedesk: "helpdesk",
  sharepoint: "sharepoint",
  teams: "teams",
  todo: "planner",
  word: "word",
};

function normalizeToken(value: string): string {
  return value.toLowerCase().trim().replace(/[^a-z0-9]+/g, "");
}

function isAppKey(value: string): value is AppKey {
  return value in APP_CATALOG;
}

export function normalizeAppKey(app: string): AppKey {
  const token = normalizeToken(app || "");
  if (!token) return "general";
  if (isAppKey(token)) return token;
  return APP_ALIASES[token] ?? "general";
}

export function getAppCatalogEntry(app: string): { key: AppKey; label: string; iconName: AppIconName } {
  const key = normalizeAppKey(app);
  const entry = APP_CATALOG[key];
  return { key, label: entry.label, iconName: entry.iconName };
}

