import * as React from "react";
import {
  AppsRegular,
  BookOpenRegular,
  ChatRegular,
  ClipboardTaskRegular,
  DocumentTextRegular,
  FolderRegular,
  MailRegular,
  QuestionCircleRegular,
  WrenchRegular,
} from "@fluentui/react-icons";

const APP_ALIASES: Record<string, string> = {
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

const ICON_BY_APP: Record<string, React.ReactNode> = {
  excel: <DocumentTextRegular />,
  helpdesk: <WrenchRegular />,
  microsoft365: <AppsRegular />,
  onedrive: <FolderRegular />,
  onenote: <BookOpenRegular />,
  outlook: <MailRegular />,
  planner: <ClipboardTaskRegular />,
  powerpoint: <DocumentTextRegular />,
  sharepoint: <FolderRegular />,
  teams: <ChatRegular />,
  word: <DocumentTextRegular />,
};

function normalizeApp(app: string): string {
  return app.toLowerCase().trim().replace(/[^a-z0-9]+/g, "");
}

export function getAppIcon(app: string): React.ReactNode {
  const normalized = normalizeApp(app || "");
  const canonical = APP_ALIASES[normalized] ?? normalized;

  return ICON_BY_APP[canonical] ?? <QuestionCircleRegular />;
}
