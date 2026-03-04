export type AgentSource = "official" | "community";

export type AgentAttachmentRecord = {
  id: string;
  name: string;
  contentType: string;
  url: string;
  size?: number;
  uploadedAt: string;
  uploadedByUpn: string;
  uploadedByName: string;
};

export type AgentRecord = {
  id: string;
  name: string;
  short: string;
  longDescription?: string;
  iconUrl?: string;
  screenshots: string[];
  prompts: string[];
  author: string;
  department: string;
  source: AgentSource;
  requirements: string[];
  tags: string[];
  agentUrl: string;
  isOfficial?: boolean;
  createdByUpn?: string;
  createdByName?: string;
  createdAt: string;
  updatedAt: string;
  attachments?: AgentAttachmentRecord[];
};
