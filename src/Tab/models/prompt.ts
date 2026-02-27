export type PromptSort = "popular" | "recent" | "top";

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
  votedByUpns: string[];
  tags: string[];
  examples?: string[];
  updatedAt: string;

  // API-compatible fields
  promptText?: string;
  description?: string;
  createdByUpn?: string;
  createdByName?: string;
  voteCount?: number;

  createdAt: string;
};

export type PromptPreferences = {
  query: string;
  appFilter: string;
  teamFilter: string;
  sortBy: PromptSort;
};
