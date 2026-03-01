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

export type AgentCatalogItem = {
  id: string;
  name: string;
  short: string;
  longDescription?: string;
  iconUrl?: string;
  screenshots?: string[];
  prompts: string[];
  author: string;
  department: string;
  source: "official" | "community";
  requirements: string[];
  tags: string[];
  agentUrl: string;
  createdByName: string;
  createdByUpn?: string;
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

export const AGENT_CATALOG: AgentCatalogItem[] = [
  {
    id: "agent-1",
    name: "Sales Assistant",
    short: "Helps sales teams draft emails, summarize calls, and fetch account context.",
    iconUrl:
      "https://images.pexels.com/photos/5872359/pexels-photo-5872359.jpeg?_gl=1*aimfwv*_ga*MTA4NDQ1MjAwOS4xNzcxOTA1NDQz*_ga_8JE65Q40S6*czE3NzE5MDU0NDIkbzEkZzEkdDE3NzE5MDU0NjYkajM2JGwwJGgw",
    screenshots: [
      "https://images.pexels.com/photos/5872359/pexels-photo-5872359.jpeg?_gl=1*aimfwv*_ga*MTA4NDQ1MjAwOS4xNzcxOTA1NDQz*_ga_8JE65Q40S6*czE3NzE5MDU0NDIkbzEkZzEkdDE3NzE5MDU0NjYkajM2JGwwJGgw",
      "https://images.pexels.com/photos/5632386/pexels-photo-5632386.jpeg?_gl=1*1ju1rxq*_ga*MTA4NDQ1MjAwOS4xNzcxOTA1NDQz*_ga_8JE65Q40S6*czE3NzE5MDU0NDIkbzEkZzEkdDE3NzE5MDU3MDkkajUwJGwwJGgw",
    ],
    prompts: [
      "Draft a follow-up email for Prospect A after our call.",
      "Summarize the last 3 interactions with Account X.",
    ],
    author: "Contoso AI Team",
    department: "Sales",
    source: "official",
    requirements: ["SharePoint: /sites/Sales", "Graph permissions: Mail.ReadWrite"],
    tags: ["Sales", "Email", "CRM"],
    agentUrl: "https://teams.microsoft.com/l/app/00000000-0000-0000-0000-000000000001?agent=agent-1",
    createdByName: "Contoso AI Team",
  },
  {
    id: "agent-2",
    name: "HR Onboarding Helper",
    short: "Guides new hires through paperwork and schedules orientation tasks.",
    iconUrl:
      "https://plus.unsplash.com/premium_photo-1661963259030-00c80bed02da?q=80&w=3270&auto=format&fit=crop&ixlib=rb-4.1.0&ixid=M3wxMjA3fDB8MHxwaG90by1wYWdlfHx8fGVufDB8fHx8fA%3D%3D",
    screenshots: [
      "https://plus.unsplash.com/premium_photo-1661963259030-00c80bed02da?q=80&w=3270&auto=format&fit=crop&ixlib=rb-4.1.0&ixid=M3wxMjA3fDB8MHxwaG90by1wYWdlfHx8fGVufDB8fHx8fA%3D%3D",
    ],
    prompts: [
      "Create an onboarding checklist for a Product Manager.",
      "List required forms for new contractors.",
    ],
    author: "HR Modernization",
    department: "HR",
    source: "official",
    requirements: ["SharePoint: /sites/HR", "Forms access"],
    tags: ["HR", "Onboarding"],
    agentUrl: "https://teams.microsoft.com/l/app/00000000-0000-0000-0000-000000000002?agent=agent-2",
    createdByName: "HR Modernization",
  },
  {
    id: "agent-3",
    name: "IT Support Chatbot",
    short: "Troubleshoots common employee issues and creates tickets when needed.",
    iconUrl:
      "https://plus.unsplash.com/premium_photo-1661572867239-41b14b2ece0d?q=80&w=3132&auto=format&fit=crop&ixlib=rb-4.1.0&ixid=M3wxMjA3fDB8MHxwaG90by1wYWdlfHx8fGVufDB8fHx8fA%3D%3D",
    screenshots: [
      "https://plus.unsplash.com/premium_photo-1661572867239-41b14b2ece0d?q=80&w=3132&auto=format&fit=crop&ixlib=rb-4.1.0&ixid=M3wxMjA3fDB8MHxwaG90by1wYWdlfHx8fGVufDB8fHx8fA%3D%3D",
    ],
    prompts: ["Help me troubleshoot VPN connection issues.", "Open a ticket for a laptop repair."],
    author: "Internal IT",
    department: "IT",
    source: "official",
    requirements: ["ServiceNow integration", "VPN logs access"],
    tags: ["IT", "Support", "Tickets"],
    agentUrl: "https://teams.microsoft.com/l/app/00000000-0000-0000-0000-000000000003?agent=agent-3",
    createdByName: "Internal IT",
  },
];
