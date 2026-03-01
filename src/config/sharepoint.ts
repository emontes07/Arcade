export type SharePointListNames = {
  prompts: string;
  agents: string;
  useCases: string;
  adminSettings: string;
};

export type SharePointConfig = {
  siteUrl: string;
  lists: SharePointListNames;
  attachmentsLibrary: string;
};

// Placeholder for Milestone 2 runtime wiring.
export const SHAREPOINT_CONFIG: SharePointConfig = {
  siteUrl: process.env.SHAREPOINT_SITE_URL || "",
  lists: {
    prompts: "Prompts",
    agents: "Agents",
    useCases: "UseCases",
    adminSettings: "AdminSettings",
  },
  attachmentsLibrary: "Attachments",
};
