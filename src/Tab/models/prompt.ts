export type PromptSort = "popular" | "recent";

export type PromptRecord = {
  id: string;
  title: string;
  app: string;
  team: string;
  text: string;
  author: string;
  usage: number;
  tags: string[];
  examples?: string[];
  createdAt: string;
  updatedAt: string;
};

export type PromptPreferences = {
  query: string;
  appFilter: string;
  teamFilter: string;
  sortBy: PromptSort;
};
