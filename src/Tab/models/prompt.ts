export type PromptSort = "popular" | "recent" | "top";

export type AttachmentRecord = {
  id: string;
  promptId: string;
  fileName: string;
  contentType: string;
  size: number;
  url: string;
  uploadedByUpn: string;
  uploadedByName: string;
  uploadedAt: string;
  createdAt?: string;
};

export type PromptComment = {
  id: string;
  promptId: string;
  text: string;
  createdByUpn: string;
  createdByName: string;
  createdAt: string;
};

export type PromptRecord = {
  id: string;
  title: string;

  // Existing tab fields
  app: string;
  team: string;
  text: string;
  author: string;
  usage: number;
  votes: number;
  votersUpn: string[];
  votedByUpns: string[];
  savedByUpns?: string[];
  tags: string[];
  examples?: string[];
  agentId?: string;
  agentName?: string;
  agentUrl?: string;
  coverImageUrl?: string;
  coverImageSelected?: boolean;
  isOfficial?: boolean;
  attachments?: AttachmentRecord[];
  updatedAt: string;

  // API-compatible fields
  promptText?: string;
  description?: string;
  createdByUpn: string;
  createdByName: string;
  voteCount?: number;
  arcadeId?: string;

  createdAt: string;
};

export type PromptPreferences = {
  query: string;
  appFilter: string;
  agentFilter: string;
  teamFilter: string;
  officialFilter: "all" | "official";
  sortBy: PromptSort;
};
