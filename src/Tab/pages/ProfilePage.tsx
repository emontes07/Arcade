import * as React from "react";
import {
  Avatar,
  Body1,
  Button,
  Card,
  Divider,
  Field,
  MessageBar,
  MessageBarBody,
  Subtitle2,
  Text,
  Textarea,
  Title1,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import { useCurrentUser } from "../hooks/useCurrentUser";
import { useAppSettings } from "../hooks/useAppSettings";
import { getProfile, subscribeProfile, upsertProfile } from "../data/profileStore";
import {
  getAllPrompts,
  subscribePrompts,
  toggleSavePrompt,
  updatePromptUsage,
} from "../data/promptsStore";
import {
  getAllAgents,
  subscribeAgents,
  updateAgent,
} from "../data/agentsStore";
import { getAllUseCases, subscribeUseCases } from "../data/useCasesStore";
import { ProfileRecord } from "../models/profile";
import { PromptRecord } from "../models/prompt";
import { AgentAttachmentRecord, AgentRecord } from "../models/agent";
import { UseCaseRecord } from "../models/useCase";
import PromptDetailsDialog from "./prompts/PromptDetailsDialog";
import AgentDetailsDialog from "./agents/AgentDetailsDialog";
import UseCaseDetailsDialog from "./usecases/UseCaseDetailsDialog";

/**
 * Manual test notes:
 * 1) Upload avatar -> refresh page -> avatar still visible.
 * 2) Save bio -> refresh page -> bio persists.
 * 3) Bookmark a prompt in Prompt Library -> return to Profile -> Bookmarked Prompts count updates.
 */

type DashboardTarget = "prompts" | "agents" | "usecases" | "usecasesMine";

type Props = {
  onNavigate?: (target: DashboardTarget) => void;
};

type DashboardCounts = {
  bookmarkedPrompts: number;
  myPrompts: number;
  myAgents: number;
  myUseCases: number;
};

type ProviderMode = "local" | "sharepoint" | "unknown";
const SHAREPOINT_BOOKMARKS_KEY_PREFIX = "adoptionArcade.prompts.bookmarks.sharepoint.v1";

const useStyles = makeStyles({
  root: {
    display: "grid",
    gap: "16px",
  },
  header: {
    display: "grid",
    gap: "6px",
  },
  profileCard: {
    display: "grid",
    gap: "14px",
    padding: "16px",
    borderRadius: "12px",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
  },
  profileMain: {
    display: "grid",
    gridTemplateColumns: "auto 1fr",
    gap: "16px",
    alignItems: "start",
    "@media (max-width: 680px)": {
      gridTemplateColumns: "1fr",
    },
  },
  photoActions: {
    display: "grid",
    gap: "8px",
    alignContent: "start",
  },
  editor: {
    display: "grid",
    gap: "12px",
  },
  dashboard: {
    display: "grid",
    gridTemplateColumns: "repeat(auto-fit, minmax(210px, 1fr))",
    gap: "12px",
  },
  tile: {
    display: "grid",
    gap: "8px",
    padding: "14px",
    borderRadius: "12px",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground1,
  },
  tileCount: {
    fontSize: "28px",
    lineHeight: "32px",
    fontWeight: 700,
  },
  sectionsGrid: {
    display: "grid",
    gap: "12px",
  },
  sectionCard: {
    display: "grid",
    gap: "10px",
    padding: "14px",
    borderRadius: "12px",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
  },
  sectionHeader: {
    display: "flex",
    justifyContent: "space-between",
    alignItems: "center",
    gap: "10px",
    flexWrap: "wrap",
  },
  list: {
    display: "grid",
    gap: "8px",
  },
  item: {
    display: "grid",
    gap: "8px",
    padding: "10px",
    borderRadius: "10px",
    backgroundColor: tokens.colorNeutralBackground2,
    border: `1px solid ${tokens.colorNeutralStroke2}`,
  },
  itemHeader: {
    display: "grid",
    gap: "4px",
  },
  itemTitle: {
    fontWeight: 600,
  },
  itemMeta: {
    color: tokens.colorNeutralForeground3,
  },
  actions: {
    display: "flex",
    gap: "8px",
    flexWrap: "wrap",
  },
  empty: {
    color: tokens.colorNeutralForeground3,
  },
});

function normalizeUpn(value: string): string {
  return (value || "").trim().toLowerCase();
}

function normalizeProviderMode(value: string | null): ProviderMode {
  const normalized = (value || "").trim().toLowerCase();
  if (normalized === "local" || normalized === "sharepoint") {
    return normalized;
  }
  return "unknown";
}

function isNumericPromptId(value: string): boolean {
  return /^\d+$/.test((value || "").trim());
}

function getSharePointBookmarksKey(upn: string): string {
  const normalizedUpn = normalizeUpn(upn) || "unknown";
  return `${SHAREPOINT_BOOKMARKS_KEY_PREFIX}.${normalizedUpn}`;
}

function readSharePointBookmarkedPromptIds(upn: string): Set<string> {
  const normalizedUpn = normalizeUpn(upn);
  if (!normalizedUpn) return new Set<string>();
  try {
    const raw = localStorage.getItem(getSharePointBookmarksKey(upn));
    if (!raw) return new Set<string>();
    const parsed = JSON.parse(raw) as unknown;
    if (!Array.isArray(parsed)) return new Set<string>();
    return new Set(
      parsed
        .map((item) => (typeof item === "string" ? item.trim() : ""))
        .filter((id) => id.length > 0)
    );
  } catch {
    return new Set<string>();
  }
}

function writeSharePointBookmarkedPromptIds(upn: string, promptIds: Set<string>): void {
  const normalizedUpn = normalizeUpn(upn);
  if (!normalizedUpn) return;
  localStorage.setItem(
    getSharePointBookmarksKey(upn),
    JSON.stringify(Array.from(promptIds.values()).filter((id) => id.trim().length > 0))
  );
}

function mergeSavedStateForUser(prompt: PromptRecord, userUpn: string, shouldBeSaved: boolean): PromptRecord {
  const currentSaved = Array.isArray(prompt.savedByUpns) ? prompt.savedByUpns : [];
  const userKey = normalizeUpn(userUpn);
  const withoutUser = currentSaved.filter((upn) => normalizeUpn(upn) !== userKey);
  return {
    ...prompt,
    savedByUpns: shouldBeSaved ? [...withoutUser, userUpn] : withoutUser,
  };
}

function applySharePointBookmarks(prompts: PromptRecord[], userUpn: string): PromptRecord[] {
  const bookmarkedIds = readSharePointBookmarkedPromptIds(userUpn);
  return prompts.map((prompt) => mergeSavedStateForUser(prompt, userUpn, bookmarkedIds.has(prompt.id)));
}

function migrateUnknownBookmarksToResolvedUser(upn: string): void {
  const resolved = normalizeUpn(upn);
  if (!resolved || resolved === "unknown@unknown") return;

  const unknownBookmarks = readSharePointBookmarkedPromptIds("unknown@unknown");
  if (unknownBookmarks.size === 0) return;

  const resolvedBookmarks = readSharePointBookmarkedPromptIds(upn);
  const merged = new Set<string>([...resolvedBookmarks, ...unknownBookmarks]);
  writeSharePointBookmarkedPromptIds(upn, merged);
  localStorage.removeItem(getSharePointBookmarksKey("unknown@unknown"));
}

function normalizeDisplayName(name: string, upn: string): string {
  const normalizedName = (name || "").trim();
  if (normalizedName && normalizedName.toLowerCase() !== "unknown") return normalizedName;

  const normalizedUpn = (upn || "").trim();
  if (normalizedUpn && normalizedUpn.toLowerCase() !== "unknown@unknown") return normalizedUpn;

  return "Unknown";
}

function resolvePromptAuthor(prompt: PromptRecord): string {
  const candidates = [prompt.author, prompt.createdByName, prompt.createdByUpn]
    .map((value) => (typeof value === "string" ? value.trim() : ""));

  for (const candidate of candidates) {
    const key = candidate.toLowerCase();
    if (!candidate || key === "unknown" || key === "unknown@unknown") continue;
    return candidate;
  }

  return "Unknown";
}

function makeProfileRecord(upn: string, name: string, bio: string, avatarDataUrl: string): ProfileRecord {
  return {
    upn: normalizeUpn(upn) || "unknown@unknown",
    name: normalizeDisplayName(name, upn),
    bio: bio.trim() || undefined,
    avatarDataUrl: avatarDataUrl.trim() || undefined,
    updatedAt: new Date().toISOString(),
  };
}

function readFileAsDataUrl(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(typeof reader.result === "string" ? reader.result : "");
    reader.onerror = () => reject(new Error("Could not read this file."));
    reader.readAsDataURL(file);
  });
}

export default function ProfilePage(props: Props) {
  const styles = useStyles();
  const currentUser = useCurrentUser();
  const { settings: appSettings } = useAppSettings();
  const displayName = normalizeDisplayName(currentUser.name, currentUser.upn);

  const [bio, setBio] = React.useState("");
  const [avatarDataUrl, setAvatarDataUrl] = React.useState("");
  const [statusMessage, setStatusMessage] = React.useState<string | null>(null);
  const [statusIntent, setStatusIntent] = React.useState<"success" | "error">("success");
  const [isSavingBio, setIsSavingBio] = React.useState(false);
  const [isUploadingAvatar, setIsUploadingAvatar] = React.useState(false);
  const [dataProviderMode, setDataProviderMode] = React.useState<ProviderMode>("unknown");
  const [prompts, setPrompts] = React.useState<PromptRecord[]>(() => getAllPrompts());
  const [agents, setAgents] = React.useState<AgentRecord[]>(() => getAllAgents());
  const [useCases, setUseCases] = React.useState<UseCaseRecord[]>(() => getAllUseCases());
  const [selectedPrompt, setSelectedPrompt] = React.useState<PromptRecord | null>(null);
  const [selectedAgent, setSelectedAgent] = React.useState<AgentRecord | null>(null);
  const [selectedUseCase, setSelectedUseCase] = React.useState<UseCaseRecord | null>(null);

  const refreshProfile = React.useCallback(() => {
    const stored = getProfile(currentUser.upn);
    setBio(stored?.bio || "");
    setAvatarDataUrl(stored?.avatarDataUrl || "");
  }, [currentUser.upn]);

  React.useEffect(() => {
    refreshProfile();
    return subscribeProfile(() => refreshProfile());
  }, [refreshProfile]);

  React.useEffect(() => {
    let cancelled = false;

    async function detectProviderMode() {
      try {
        const response = await fetch("/api/config");
        let mode: ProviderMode = "unknown";
        if (response.ok) {
          const payload = (await response.json().catch(() => null)) as { dataProvider?: string } | null;
          mode = normalizeProviderMode(payload?.dataProvider ?? null);
        }
        if (mode === "unknown") {
          const probe = await fetch("/api/prompts");
          mode = normalizeProviderMode(probe.headers.get("x-data-provider"));
        }
        if (!cancelled && mode !== "unknown") {
          setDataProviderMode(mode);
        }
      } catch {
        if (!cancelled) {
          setDataProviderMode("local");
        }
      }
    }

    void detectProviderMode();
    return () => {
      cancelled = true;
    };
  }, []);

  React.useEffect(() => {
    let isActive = true;
    let unsubPrompts: (() => void) | null = null;

    async function loadPrompts() {
      if (dataProviderMode === "sharepoint") {
        try {
          const response = await fetch("/api/prompts");
          const modeFromHeader = normalizeProviderMode(response.headers.get("x-data-provider"));
          if (modeFromHeader !== "unknown" && modeFromHeader !== dataProviderMode && isActive) {
            setDataProviderMode(modeFromHeader);
          }
          if (!response.ok) {
            if (isActive) setPrompts([]);
            return;
          }
          const payload = (await response.json().catch(() => null)) as PromptRecord[] | null;
          const apiPrompts = Array.isArray(payload) ? payload : [];
          if (!isActive) return;
          setPrompts(
            applySharePointBookmarks(
              apiPrompts.filter((prompt) => isNumericPromptId(prompt.id)),
              currentUser.upn
            )
          );
        } catch {
          if (isActive) setPrompts([]);
        }
        return;
      }

      if (dataProviderMode === "local" || dataProviderMode === "unknown") {
        if (!isActive) return;
        setPrompts(getAllPrompts());
        unsubPrompts = subscribePrompts(() => setPrompts(getAllPrompts()));
      }
    }

    setAgents(getAllAgents());
    setUseCases(getAllUseCases());
    const unsubAgents = subscribeAgents(() => setAgents(getAllAgents()));
    const unsubUseCases = subscribeUseCases(() => setUseCases(getAllUseCases()));
    void loadPrompts();

    return () => {
      isActive = false;
      if (unsubPrompts) unsubPrompts();
      unsubAgents();
      unsubUseCases();
    };
  }, [dataProviderMode, currentUser.upn]);

  React.useEffect(() => {
    if (dataProviderMode !== "sharepoint") return;
    const currentUpn = (currentUser.upn || "").trim();
    if (!currentUpn) return;

    migrateUnknownBookmarksToResolvedUser(currentUpn);
    setPrompts((current) => applySharePointBookmarks(current, currentUpn));
  }, [currentUser.upn, dataProviderMode]);

  React.useEffect(() => {
    if (!statusMessage) return;
    const timeoutId = window.setTimeout(() => setStatusMessage(null), 2400);
    return () => window.clearTimeout(timeoutId);
  }, [statusMessage]);

  React.useEffect(() => {
    if (!selectedPrompt) return;
    const refreshed = prompts.find((prompt) => prompt.id === selectedPrompt.id) || null;
    setSelectedPrompt(refreshed);
  }, [prompts, selectedPrompt]);

  React.useEffect(() => {
    if (!selectedAgent) return;
    const refreshed = agents.find((agent) => agent.id === selectedAgent.id) || null;
    setSelectedAgent(refreshed);
  }, [agents, selectedAgent]);

  React.useEffect(() => {
    if (!selectedUseCase) return;
    const refreshed = useCases.find((item) => item.id === selectedUseCase.id) || null;
    setSelectedUseCase(refreshed);
  }, [useCases, selectedUseCase]);

  const userKey = normalizeUpn(currentUser.upn);

  const bookmarkedPromptsAll = React.useMemo(() => {
    return prompts.filter((prompt) =>
      (Array.isArray(prompt.savedByUpns) ? prompt.savedByUpns : []).some(
        (upn) => normalizeUpn(upn) === userKey
      )
    );
  }, [prompts, userKey]);
  const bookmarkedPrompts = React.useMemo(() => bookmarkedPromptsAll.slice(0, 5), [bookmarkedPromptsAll]);
  const myPromptsAll = React.useMemo(
    () => prompts.filter((prompt) => normalizeUpn(prompt.createdByUpn) === userKey),
    [prompts, userKey]
  );
  const myPrompts = React.useMemo(() => myPromptsAll.slice(0, 5), [myPromptsAll]);
  const myAgentsAll = React.useMemo(
    () => agents.filter((agent) => normalizeUpn(agent.createdByUpn || "") === userKey),
    [agents, userKey]
  );
  const myAgents = React.useMemo(() => myAgentsAll.slice(0, 5), [myAgentsAll]);
  const myUseCasesAll = React.useMemo(
    () => useCases.filter((item) => normalizeUpn(item.createdByUpn) === userKey),
    [useCases, userKey]
  );
  const myUseCases = React.useMemo(() => myUseCasesAll.slice(0, 5), [myUseCasesAll]);

  const counts: DashboardCounts = {
    bookmarkedPrompts: bookmarkedPromptsAll.length,
    myPrompts: myPromptsAll.length,
    myAgents: myAgentsAll.length,
    myUseCases: myUseCasesAll.length,
  };

  function saveProfile(nextBio: string, nextAvatarDataUrl: string) {
    const record = makeProfileRecord(currentUser.upn, displayName, nextBio, nextAvatarDataUrl);
    upsertProfile(record);
  }

  async function onSaveBio() {
    setIsSavingBio(true);
    try {
      saveProfile(bio, avatarDataUrl);
      setStatusMessage("Bio saved.");
      setStatusIntent("success");
    } catch {
      setStatusMessage("Could not save bio right now.");
      setStatusIntent("error");
    } finally {
      setIsSavingBio(false);
    }
  }

  async function onAvatarSelected(event: React.ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];
    event.target.value = "";
    if (!file) return;

    setIsUploadingAvatar(true);
    try {
      const dataUrl = await readFileAsDataUrl(file);
      if (!dataUrl) {
        throw new Error("Could not read this file.");
      }
      setAvatarDataUrl(dataUrl);
      saveProfile(bio, dataUrl);
      setStatusMessage("Profile photo updated.");
      setStatusIntent("success");
    } catch {
      setStatusMessage("Could not update profile photo.");
      setStatusIntent("error");
    } finally {
      setIsUploadingAvatar(false);
    }
  }

  function onRemoveAvatar() {
    setAvatarDataUrl("");
    saveProfile(bio, "");
    setStatusMessage("Profile photo removed.");
    setStatusIntent("success");
  }

  function showStatus(message: string, intent: "success" | "error") {
    setStatusMessage(message);
    setStatusIntent(intent);
  }

  async function copyText(value: string, successMessage: string): Promise<boolean> {
    if (!navigator.clipboard) {
      showStatus("Clipboard is unavailable in this context.", "error");
      return false;
    }
    try {
      await navigator.clipboard.writeText(value);
      showStatus(successMessage, "success");
      return true;
    } catch {
      showStatus("Clipboard is unavailable in this context.", "error");
      return false;
    }
  }

  async function copyPrompt(prompt: PromptRecord) {
    const copied = await copyText(prompt.text || "", "Copied prompt.");
    if (copied) {
      updatePromptUsage(prompt.id, 1);
    }
  }

  function toggleBookmark(prompt: PromptRecord) {
    if (dataProviderMode === "sharepoint") {
      const userUpn = currentUser.upn.trim();
      const userUpnKey = normalizeUpn(userUpn);
      if (!userUpnKey) {
        showStatus("Could not update bookmark right now.", "error");
        return;
      }

      const bookmarkedIds = readSharePointBookmarkedPromptIds(userUpn);
      const isCurrentlySaved = bookmarkedIds.has(prompt.id);
      if (isCurrentlySaved) {
        bookmarkedIds.delete(prompt.id);
      } else {
        bookmarkedIds.add(prompt.id);
      }
      writeSharePointBookmarkedPromptIds(userUpn, bookmarkedIds);

      setPrompts((current) =>
        current.map((item) =>
          item.id === prompt.id
            ? mergeSavedStateForUser(item, userUpn, !isCurrentlySaved)
            : item
        )
      );
      showStatus(!isCurrentlySaved ? "Prompt bookmarked." : "Bookmark removed.", "success");
      return;
    }

    const updated = toggleSavePrompt(prompt.id, currentUser.upn);
    if (!updated) {
      showStatus("Could not update bookmark right now.", "error");
      return;
    }
    const nowBookmarked = (updated.savedByUpns || []).some(
      (upn) => normalizeUpn(upn) === userKey
    );
    showStatus(nowBookmarked ? "Prompt bookmarked." : "Bookmark removed.", "success");
  }

  async function sharePrompt(prompt: PromptRecord) {
    await copyText(`Prompt: ${prompt.title}\n\n${prompt.text}`, "Copied prompt share text.");
  }

  function openAgent(agent: AgentRecord) {
    const url = (agent.agentUrl || "").trim();
    if (!url) {
      showStatus("No link provided yet.", "error");
      return;
    }
    window.open(url, "_blank", "noopener,noreferrer");
  }

  async function copyAgentLink(agent: AgentRecord) {
    const url = (agent.agentUrl || "").trim();
    if (!url) {
      showStatus("No link provided yet.", "error");
      return;
    }
    await copyText(url, "Copied agent link.");
  }

  async function addAgentAttachments(agent: AgentRecord, files: File[]) {
    const ownerUpn = normalizeUpn(agent.createdByUpn || "");
    if (!userKey || !ownerUpn || userKey !== ownerUpn) {
      showStatus("Only the creator can add attachments to this agent.", "error");
      return;
    }

    const validFiles = files.filter((file) => {
      const type = (file.type || "").toLowerCase();
      return type.startsWith("image/") || type === "application/pdf";
    });

    if (validFiles.length === 0) {
      showStatus("Only image and PDF files are supported.", "error");
      return;
    }

    const now = new Date().toISOString();
    const added: AgentAttachmentRecord[] = validFiles.map((file) => ({
      id: `${Date.now()}-${Math.random()}-${file.name}`.replace(/\s+/g, "-"),
      name: file.name,
      contentType: file.type || "application/octet-stream",
      url: URL.createObjectURL(file),
      size: file.size,
      uploadedAt: now,
      uploadedByUpn: currentUser.upn,
      uploadedByName: displayName,
    }));

    const updated = updateAgent(agent.id, {
      attachments: [...(agent.attachments || []), ...added],
    });

    if (!updated) {
      showStatus("Could not add attachment right now.", "error");
      return;
    }

    showStatus(`Added ${added.length} attachment${added.length === 1 ? "" : "s"}.`, "success");
  }

  function redirectPromptOwnerAction(action: "edit" | "delete") {
    showStatus(
      action === "edit"
        ? "Open Prompt Library to edit this prompt."
        : "Open Prompt Library to delete this prompt.",
      "success"
    );
    props.onNavigate?.("prompts");
  }

  return (
    <div className={styles.root}>
      <div className={styles.header}>
        <Title1 style={{ margin: 0 }}>Profile</Title1>
        <Body1 style={{ margin: 0 }}>Manage your profile and track your activity across Arcade.</Body1>
      </div>

      <Card className={styles.profileCard}>
        <div className={styles.profileMain}>
          <div className={styles.photoActions}>
            <Avatar
              size={96}
              name={currentUser.name || currentUser.upn}
              image={avatarDataUrl ? { src: avatarDataUrl } : undefined}
              color="colorful"
            />
            <input
              id="profile-avatar-input"
              type="file"
              accept="image/*"
              onChange={onAvatarSelected}
              style={{ display: "none" }}
            />
            <Button
              appearance="secondary"
              onClick={() => document.getElementById("profile-avatar-input")?.click()}
              disabled={isUploadingAvatar}
            >
              {isUploadingAvatar ? "Uploading..." : "Upload photo"}
            </Button>
            <Button appearance="subtle" onClick={onRemoveAvatar} disabled={!avatarDataUrl}>
              Remove photo
            </Button>
          </div>

          <div className={styles.editor}>
            <Text weight="semibold">{displayName}</Text>
            <Text size={200}>{currentUser.upn}</Text>
            <Field label="Bio">
              <Textarea
                value={bio}
                onChange={(_, data) => setBio(data.value)}
                placeholder="Tell your team what you focus on..."
                resize="vertical"
                rows={4}
              />
            </Field>
            <div>
              <Button appearance="primary" onClick={onSaveBio} disabled={isSavingBio}>
                {isSavingBio ? "Saving..." : "Save bio"}
              </Button>
            </div>
          </div>
        </div>
      </Card>

      <div>
        <Title1 style={{ margin: "0 0 8px 0", fontSize: "22px", lineHeight: "28px" }}>My dashboard</Title1>
        <div className={styles.dashboard}>
          <Card className={styles.tile}>
            <Text weight="semibold">Bookmarked Prompts</Text>
            <Text className={styles.tileCount}>{counts.bookmarkedPrompts}</Text>
            <Button appearance="secondary" onClick={() => props.onNavigate?.("prompts")} disabled={!props.onNavigate}>
              Open Prompt Library
            </Button>
          </Card>

          <Card className={styles.tile}>
            <Text weight="semibold">My Prompts</Text>
            <Text className={styles.tileCount}>{counts.myPrompts}</Text>
            <Button appearance="secondary" onClick={() => props.onNavigate?.("prompts")} disabled={!props.onNavigate}>
              Open Prompt Library
            </Button>
          </Card>

          <Card className={styles.tile}>
            <Text weight="semibold">My Agents</Text>
            <Text className={styles.tileCount}>{counts.myAgents}</Text>
            <Button appearance="secondary" onClick={() => props.onNavigate?.("agents")} disabled={!props.onNavigate}>
              Open Agent Catalog
            </Button>
          </Card>

          <Card className={styles.tile}>
            <Text weight="semibold">My Use Cases</Text>
            <Text className={styles.tileCount}>{counts.myUseCases}</Text>
            <Button appearance="secondary" onClick={() => props.onNavigate?.("usecasesMine")} disabled={!props.onNavigate}>
              Open My Use Cases
            </Button>
          </Card>
        </div>
      </div>

      <div className={styles.sectionsGrid}>
        <Card className={styles.sectionCard}>
          <div className={styles.sectionHeader}>
            <Subtitle2>Bookmarked Prompts</Subtitle2>
            <Text size={200}>{bookmarkedPromptsAll.length} total</Text>
          </div>
          <Divider />
          <div className={styles.list}>
            {bookmarkedPrompts.length === 0 ? (
              <Text className={styles.empty}>No bookmarked prompts yet.</Text>
            ) : (
              bookmarkedPrompts.map((prompt) => (
                <div key={prompt.id} className={styles.item}>
                  <div className={styles.itemHeader}>
                    <Text className={styles.itemTitle}>{prompt.title}</Text>
                    <Text size={200} className={styles.itemMeta}>
                      {prompt.app} • {prompt.team} • by {resolvePromptAuthor(prompt)}
                    </Text>
                  </div>
                  <div className={styles.actions}>
                    <Button size="small" appearance="secondary" onClick={() => copyPrompt(prompt)}>
                      Copy
                    </Button>
                    <Button size="small" appearance="secondary" onClick={() => toggleBookmark(prompt)}>
                      Remove bookmark
                    </Button>
                    <Button size="small" appearance="secondary" onClick={() => setSelectedPrompt(prompt)}>
                      Details
                    </Button>
                  </div>
                </div>
              ))
            )}
          </div>
        </Card>

        <Card className={styles.sectionCard}>
          <div className={styles.sectionHeader}>
            <Subtitle2>My Prompts</Subtitle2>
            <Text size={200}>{myPromptsAll.length} total</Text>
          </div>
          <Divider />
          <div className={styles.list}>
            {myPrompts.length === 0 ? (
              <Text className={styles.empty}>No prompts created by you yet.</Text>
            ) : (
              myPrompts.map((prompt) => (
                <div key={prompt.id} className={styles.item}>
                  <div className={styles.itemHeader}>
                    <Text className={styles.itemTitle}>{prompt.title}</Text>
                    <Text size={200} className={styles.itemMeta}>
                      {prompt.app} • {prompt.team} • by {resolvePromptAuthor(prompt)}
                    </Text>
                  </div>
                  <div className={styles.actions}>
                    <Button size="small" appearance="secondary" onClick={() => setSelectedPrompt(prompt)}>
                      Details
                    </Button>
                    <Button size="small" appearance="secondary" onClick={() => copyPrompt(prompt)}>
                      Copy
                    </Button>
                  </div>
                </div>
              ))
            )}
          </div>
        </Card>

        <Card className={styles.sectionCard}>
          <div className={styles.sectionHeader}>
            <Subtitle2>My Agents</Subtitle2>
            <Text size={200}>{myAgentsAll.length} total</Text>
          </div>
          <Divider />
          <div className={styles.list}>
            {myAgents.length === 0 ? (
              <Text className={styles.empty}>No agents created by you yet.</Text>
            ) : (
              myAgents.map((agent) => (
                <div key={agent.id} className={styles.item}>
                  <div className={styles.itemHeader}>
                    <Text className={styles.itemTitle}>{agent.name}</Text>
                    <Text size={200} className={styles.itemMeta}>{agent.short}</Text>
                  </div>
                  <div className={styles.actions}>
                    <Button size="small" appearance="secondary" onClick={() => openAgent(agent)}>
                      Open agent
                    </Button>
                    <Button size="small" appearance="secondary" onClick={() => setSelectedAgent(agent)}>
                      Details
                    </Button>
                  </div>
                </div>
              ))
            )}
          </div>
        </Card>

        <Card className={styles.sectionCard}>
          <div className={styles.sectionHeader}>
            <Subtitle2>My Use Cases</Subtitle2>
            <Text size={200}>{myUseCasesAll.length} total</Text>
          </div>
          <Divider />
          <div className={styles.list}>
            {myUseCases.length === 0 ? (
              <Text className={styles.empty}>No use cases created by you yet.</Text>
            ) : (
              myUseCases.map((useCase) => (
                <div key={useCase.id} className={styles.item}>
                  <div className={styles.itemHeader}>
                    <Text className={styles.itemTitle}>{useCase.useCaseName}</Text>
                    <Text size={200} className={styles.itemMeta}>
                      {useCase.function} • {useCase.category}
                    </Text>
                  </div>
                  <div className={styles.actions}>
                    <Button size="small" appearance="secondary" onClick={() => setSelectedUseCase(useCase)}>
                      View
                    </Button>
                  </div>
                </div>
              ))
            )}
          </div>
        </Card>
      </div>

      {statusMessage && (
        <MessageBar intent={statusIntent}>
          <MessageBarBody>{statusMessage}</MessageBarBody>
        </MessageBar>
      )}

      <PromptDetailsDialog
        open={!!selectedPrompt}
        prompt={selectedPrompt}
        defaultPromptImageUrl={appSettings.defaultPromptImageUrl}
        onOpenChange={(open) => {
          if (!open) setSelectedPrompt(null);
        }}
        onCopy={copyPrompt}
        onShare={sharePrompt}
        onToggleSave={toggleBookmark}
        onEdit={() => redirectPromptOwnerAction("edit")}
        onDelete={() => redirectPromptOwnerAction("delete")}
      />

      <AgentDetailsDialog
        open={!!selectedAgent}
        agent={selectedAgent}
        defaultAgentImageUrl={appSettings.defaultAgentImageUrl}
        currentUser={currentUser}
        onClose={() => setSelectedAgent(null)}
        onOpenAgent={openAgent}
        onCopyLink={copyAgentLink}
        onCopyPrompt={(prompt) => copyText(prompt, "Copied sample prompt.")}
        onAddAttachments={addAgentAttachments}
        canManage={false}
        onEdit={() => props.onNavigate?.("agents")}
        onDelete={() => props.onNavigate?.("agents")}
      />

      <UseCaseDetailsDialog
        open={!!selectedUseCase}
        useCase={selectedUseCase}
        onOpenChange={(open) => {
          if (!open) setSelectedUseCase(null);
        }}
        currentUserUpn={currentUser.upn}
        currentUserName={currentUser.name}
      />
    </div>
  );
}
