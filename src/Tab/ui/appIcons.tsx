import * as React from "react";
import {
  AppsRegular,
  BookOpenRegular,
  ChatRegular,
  ClipboardTaskRegular,
  DocumentTextRegular,
  FolderRegular,
  MailRegular,
  WrenchRegular,
} from "@fluentui/react-icons";
import { AppIconName, getAppCatalogEntry } from "../data/appCatalog";

const ICON_BY_NAME: Record<AppIconName, React.ReactNode> = {
  apps: <AppsRegular />,
  book: <BookOpenRegular />,
  chat: <ChatRegular />,
  clipboard: <ClipboardTaskRegular />,
  document: <DocumentTextRegular />,
  folder: <FolderRegular />,
  mail: <MailRegular />,
  wrench: <WrenchRegular />,
};

export function getAppIcon(app: string): React.ReactNode {
  const { iconName } = getAppCatalogEntry(app);
  return ICON_BY_NAME[iconName] ?? <AppsRegular />;
}
