import { PromptRecord } from "../../Tab/models/prompt";

export type Prompt = PromptRecord;

export interface IDataProvider {
  getPrompts(): Promise<Prompt[]>;
  getPromptById(id: string): Promise<Prompt | null>;
  createPrompt(prompt: Prompt): Promise<Prompt>;
  updatePrompt(id: string, prompt: Partial<Prompt>): Promise<void>;
  deletePrompt(id: string): Promise<void>;
  upvotePrompt(id: string, userUpn: string): Promise<void>;
  incrementUsage(id: string): Promise<void>;
}
