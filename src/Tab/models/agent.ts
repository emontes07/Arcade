export type AgentImageRecord = {
  id: string;
  fileName: string;
  contentType: string;
  size: number;
  uploadedAt: string;
};

export type AgentAttachmentRecord = {
  name: string;
  contentType: string;
  url: string;
};

export type AgentRecord = {
  id: string;
  name: string;
  short: string;
  author: string;
  agentUrl: string;
  screenshots: string[];
  prompts: string[];
  requirements: string[];
  tags: string[];
  images?: AgentImageRecord[];
  attachments?: AgentAttachmentRecord[];
  source?: "curated" | "community";
  createdByUpn: string;
  createdByName: string;
  createdAt: string;
  updatedAt: string;
};
