import { PROMPTS_SEED } from "../../Tab/data/promptsSeed";
import {
  addPrompt,
  deletePrompt,
  listPrompts,
  seedPromptsIfEmpty,
  updatePrompt,
  updatePromptUsage,
  votePrompt,
} from "../../Tab/data/promptsStore";
import { PromptRecord } from "../../Tab/models/prompt";
import { IDataProvider, Prompt } from "./IDataProvider";

function makeNotFoundError(message = "Prompt not found"): Error & { code: string } {
  const error = new Error(message) as Error & { code: string };
  error.code = "NOT_FOUND";
  return error;
}

function findPrompt(id: string): PromptRecord | null {
  return listPrompts().find((prompt) => prompt.id === id) || null;
}

export class LocalDataProvider implements IDataProvider {
  constructor() {
    seedPromptsIfEmpty(PROMPTS_SEED);
  }

  async getPrompts(): Promise<Prompt[]> {
    return listPrompts();
  }

  async getPromptById(id: string): Promise<Prompt | null> {
    return findPrompt(id);
  }

  async createPrompt(prompt: Prompt): Promise<Prompt> {
    return addPrompt(prompt);
  }

  async updatePrompt(id: string, promptPatch: Partial<Prompt>): Promise<void> {
    const current = findPrompt(id);
    if (!current) {
      throw makeNotFoundError();
    }

    const updated = updatePrompt({
      ...current,
      ...promptPatch,
      id: current.id,
      updatedAt: promptPatch.updatedAt || new Date().toISOString(),
    });

    if (!updated) {
      throw makeNotFoundError();
    }
  }

  async deletePrompt(id: string): Promise<void> {
    const deleted = deletePrompt(id);
    if (!deleted) {
      throw makeNotFoundError();
    }
  }

  async upvotePrompt(id: string, userUpn: string): Promise<void> {
    const updated = votePrompt(id, userUpn);
    if (!updated) {
      throw makeNotFoundError();
    }
  }

  async incrementUsage(id: string): Promise<void> {
    const current = findPrompt(id);
    if (!current) {
      throw makeNotFoundError();
    }

    updatePromptUsage(id, 1);
  }
}
