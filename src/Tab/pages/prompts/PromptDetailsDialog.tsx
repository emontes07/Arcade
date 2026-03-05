import * as React from "react";
import {
  Badge,
  Button,
  Dialog,
  DialogActions,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
  DialogTrigger,
  Text,
  Textarea,
} from "@fluentui/react-components";
import { AttachmentRecord, PromptComment, PromptRecord } from "../../models/prompt";
import { useCurrentUser } from "../../hooks/useCurrentUser";
import { getAppIcon } from "../../ui/appIcons";
import defaultPromptImage from "../../assets/prompt-default.png";
const MAX_ATTACHMENT_BYTES = 4 * 1024 * 1024;
const ALLOWED_ATTACHMENT_EXTENSIONS = new Set([".png", ".jpg", ".jpeg", ".gif", ".pdf"]);
const ALLOWED_ATTACHMENT_MIME_TYPES = new Set([
  "image/png",
  "image/jpeg",
  "image/jpg",
  "image/gif",
  "application/pdf",
]);

type Props = {
  open: boolean;
  prompt: PromptRecord | null;
  dataProviderMode?: "local" | "sharepoint" | "unknown";
  defaultPromptImageUrl?: string;
  appIcons?: Record<string, string>;
  onOpenChange: (open: boolean) => void;
  onCopy: (prompt: PromptRecord) => void | Promise<void>;
  onShare: (prompt: PromptRecord) => void | Promise<void>;
  onToggleSave: (prompt: PromptRecord) => void | Promise<void>;
  isAdmin: boolean;
  isOfficialToggleLoading?: boolean;
  onToggleOfficial: (prompt: PromptRecord, isOfficial: boolean) => void | Promise<void>;
  onEdit: (prompt: PromptRecord) => void;
  onDelete: (prompt: PromptRecord) => void | Promise<void>;
};

function formatDate(value: string): string {
  const parsed = new Date(value);
  if (Number.isNaN(parsed.getTime())) return "Unknown";
  return new Intl.DateTimeFormat(undefined, {
    month: "short",
    day: "numeric",
    year: "numeric",
  }).format(parsed);
}

function formatDateTime(value: string): string {
  const parsed = new Date(value);
  if (Number.isNaN(parsed.getTime())) return "Unknown";
  return new Intl.DateTimeFormat(undefined, {
    month: "short",
    day: "numeric",
    year: "numeric",
    hour: "numeric",
    minute: "2-digit",
  }).format(parsed);
}

function getCommentAuthorLabel(comment: PromptComment): string {
  const name = (comment.createdByName || "").trim();
  if (name && name.toLowerCase() !== "unknown") return name;

  const upn = (comment.createdByUpn || "").trim();
  if (upn && upn.toLowerCase() !== "unknown@unknown") return upn;

  return "Unknown";
}

function getPromptAuthorLabel(prompt: PromptRecord): string {
  const candidates = [prompt.author, prompt.createdByName, prompt.createdByUpn].map((value) =>
    typeof value === "string" ? value.trim() : ""
  );

  for (const candidate of candidates) {
    const key = candidate.toLowerCase();
    if (!candidate || key === "unknown" || key === "unknown@unknown") continue;
    return candidate;
  }

  return "Unknown";
}

function formatBytes(size: number): string {
  if (!Number.isFinite(size) || size < 0) return "0 B";
  if (size < 1024) return `${size} B`;
  if (size < 1024 * 1024) return `${(size / 1024).toFixed(1)} KB`;
  return `${(size / (1024 * 1024)).toFixed(1)} MB`;
}

function isImageAttachment(attachment: AttachmentRecord): boolean {
  return (attachment.contentType || "").toLowerCase().startsWith("image/");
}

function getPromptImageSrc(
  prompt: PromptRecord,
  defaultPromptImageUrl?: string
): string {
  const coverImageUrl = (prompt.coverImageUrl || "").trim();
  if (coverImageUrl) return coverImageUrl;

  return (defaultPromptImageUrl || "").trim() || defaultPromptImage;
}

function getApiError(payload: unknown): string {
  if (
    payload &&
    typeof payload === "object" &&
    !Array.isArray(payload) &&
    typeof (payload as { error?: unknown }).error === "string"
  ) {
    return (payload as { error: string }).error;
  }

  return "";
}

function isNumericPromptId(value: string): boolean {
  return /^\d+$/.test((value || "").trim());
}

function extensionFromName(name: string): string {
  const trimmed = (name || "").trim().toLowerCase();
  const index = trimmed.lastIndexOf(".");
  if (index < 0) return "";
  return trimmed.slice(index);
}

function isAllowedAttachment(file: File): boolean {
  const extension = extensionFromName(file.name);
  const mime = (file.type || "").trim().toLowerCase();
  return ALLOWED_ATTACHMENT_EXTENSIONS.has(extension) || ALLOWED_ATTACHMENT_MIME_TYPES.has(mime);
}

async function fetchAttachments(promptId: string): Promise<AttachmentRecord[]> {
  const response = await fetch(`/api/prompts/${encodeURIComponent(promptId)}/attachments`);
  const payload = (await response.json().catch(() => null)) as AttachmentRecord[] | { error?: string } | null;
  if (!response.ok) {
    const errorMessage = getApiError(payload) || "Could not load attachments.";
    if (response.status === 404 && errorMessage.toLowerCase() === "prompt not found") {
      return [];
    }
    throw new Error(errorMessage);
  }

  return Array.isArray(payload) ? payload : [];
}

type CommentsPageResponse = {
  items: PromptComment[];
  nextSkip: number | null;
};

async function fetchCommentsPage(
  promptId: string,
  skip = 0,
  take = 20
): Promise<CommentsPageResponse> {
  const params = new URLSearchParams();
  params.set("skip", String(skip));
  params.set("take", String(take));

  const response = await fetch(`/api/prompts/${encodeURIComponent(promptId)}/comments?${params.toString()}`);
  const payload = (await response.json().catch(() => null)) as
    | CommentsPageResponse
    | { error?: string }
    | null;

  if (!response.ok) {
    const errorMessage = getApiError(payload) || "Could not load comments.";
    if (response.status === 404 && errorMessage.toLowerCase() === "prompt not found") {
      return { items: [], nextSkip: null };
    }
    throw new Error(errorMessage);
  }

  if (
    payload &&
    typeof payload === "object" &&
    !Array.isArray(payload) &&
    Array.isArray((payload as CommentsPageResponse).items)
  ) {
    return {
      items: (payload as CommentsPageResponse).items,
      nextSkip:
        typeof (payload as CommentsPageResponse).nextSkip === "number"
          ? (payload as CommentsPageResponse).nextSkip
          : null,
    };
  }

  return { items: [], nextSkip: null };
}

export default function PromptDetailsDialog(props: Props) {
  const currentUser = useCurrentUser();
  const fileInputRef = React.useRef<HTMLInputElement>(null);
  const [attachments, setAttachments] = React.useState<AttachmentRecord[]>([]);
  const [attachmentsLoading, setAttachmentsLoading] = React.useState(false);
  const [attachmentsError, setAttachmentsError] = React.useState<string | null>(null);
  const [isUploadingAttachment, setIsUploadingAttachment] = React.useState(false);
  const [comments, setComments] = React.useState<PromptComment[]>([]);
  const [commentsLoading, setCommentsLoading] = React.useState(false);
  const [commentsLoadingMore, setCommentsLoadingMore] = React.useState(false);
  const [commentsError, setCommentsError] = React.useState<string | null>(null);
  const [nextCommentsSkip, setNextCommentsSkip] = React.useState<number | null>(null);
  const [commentText, setCommentText] = React.useState("");
  const [isSubmittingComment, setIsSubmittingComment] = React.useState(false);

  const prompt = props.prompt;
  const isInvalidSharePointPromptId =
    props.dataProviderMode === "sharepoint" && !!prompt && !isNumericPromptId(prompt.id);
  const sharePointPromptIdMessage = "This prompt is not backed by SharePoint. Refresh or re-create it.";

  React.useEffect(() => {
    if (!props.open || !prompt) return;
    if (isInvalidSharePointPromptId) {
      setAttachments([]);
      setAttachmentsError(null);
      setAttachmentsLoading(false);
      return;
    }
    let isActive = true;

    setAttachmentsLoading(true);
    setAttachmentsError(null);

    fetchAttachments(prompt.id)
      .then((items) => {
        if (!isActive) return;
        setAttachments(items);
      })
      .catch((error: unknown) => {
        if (!isActive) return;
        setAttachments([]);
        setAttachmentsError(error instanceof Error ? error.message : "Could not load attachments.");
      })
      .finally(() => {
        if (isActive) setAttachmentsLoading(false);
      });

    return () => {
      isActive = false;
    };
  }, [props.open, prompt?.id, isInvalidSharePointPromptId]);

  const loadInitialComments = React.useCallback(async () => {
    if (!prompt) return;
    setCommentsLoading(true);
    setCommentsError(null);

    try {
      const page = await fetchCommentsPage(prompt.id, 0, 20);
      setComments(page.items);
      setNextCommentsSkip(page.nextSkip);
    } catch (error: unknown) {
      setComments([]);
      setNextCommentsSkip(null);
      setCommentsError(error instanceof Error ? error.message : "Could not load comments.");
    } finally {
      setCommentsLoading(false);
    }
  }, [prompt]);

  React.useEffect(() => {
    if (!props.open || !prompt) return;
    setCommentText("");
    if (isInvalidSharePointPromptId) {
      setComments([]);
      setCommentsError(null);
      setNextCommentsSkip(null);
      setCommentsLoading(false);
      return;
    }
    loadInitialComments();
  }, [props.open, prompt, loadInitialComments, isInvalidSharePointPromptId]);

  async function onAttachmentChange(event: React.ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];
    event.target.value = "";
    if (!file || !prompt) return;
    if (isInvalidSharePointPromptId) {
      setAttachmentsError(sharePointPromptIdMessage);
      return;
    }
    if (!isAllowedAttachment(file)) {
      setAttachmentsError("Only PNG, JPG, GIF, and PDF files are supported.");
      return;
    }
    if (file.size > MAX_ATTACHMENT_BYTES) {
      setAttachmentsError("File too large (max 4MB).");
      return;
    }

    setIsUploadingAttachment(true);
    setAttachmentsError(null);

    try {
      const formData = new FormData();
      formData.append("file", file);
      formData.append("uploadedByUpn", currentUser.upn);
      formData.append("uploadedByName", currentUser.name);

      const response = await fetch(`/api/prompts/${encodeURIComponent(prompt.id)}/attachments`, {
        method: "POST",
        body: formData,
      });
      const payload = (await response.json().catch(() => null)) as { error?: string } | AttachmentRecord | null;
      if (!response.ok) {
        const errorMessage =
          payload && typeof payload === "object" && !Array.isArray(payload) && typeof payload.error === "string"
            ? payload.error
            : "Could not upload attachment.";
        throw new Error(errorMessage);
      }

      const refreshed = await fetchAttachments(prompt.id);
      setAttachments(refreshed);
    } catch (error: unknown) {
      setAttachmentsError(error instanceof Error ? error.message : "Could not upload attachment.");
    } finally {
      setIsUploadingAttachment(false);
    }
  }

  async function onSubmitComment() {
    if (!prompt) return;
    if (isInvalidSharePointPromptId) {
      setCommentsError(sharePointPromptIdMessage);
      return;
    }
    const text = commentText.trim();
    if (!text) {
      setCommentsError("Comment text is required.");
      return;
    }

    setIsSubmittingComment(true);
    setCommentsError(null);

    try {
      const createdByUpn = (currentUser?.upn || "").trim() || "unknown@unknown";
      const createdByName = (currentUser?.name || "").trim() || "Unknown";

      const response = await fetch(`/api/prompts/${encodeURIComponent(prompt.id)}/comments`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          text,
          createdByUpn,
          createdByName,
        }),
      });
      const payload = (await response.json().catch(() => null)) as { error?: string } | PromptComment | null;
      if (!response.ok) {
        const errorMessage =
          payload && typeof payload === "object" && !Array.isArray(payload) && typeof payload.error === "string"
            ? payload.error
            : "Could not submit comment.";
        throw new Error(errorMessage);
      }

      setCommentText("");
      await loadInitialComments();
    } catch (error: unknown) {
      setCommentsError(error instanceof Error ? error.message : "Could not submit comment.");
    } finally {
      setIsSubmittingComment(false);
    }
  }

  async function onLoadMoreComments() {
    if (!prompt || nextCommentsSkip === null || commentsLoadingMore) return;
    if (isInvalidSharePointPromptId) {
      setCommentsError(sharePointPromptIdMessage);
      return;
    }
    setCommentsLoadingMore(true);
    setCommentsError(null);

    try {
      const page = await fetchCommentsPage(prompt.id, nextCommentsSkip, 20);
      setComments((current) => [...current, ...page.items]);
      setNextCommentsSkip(page.nextSkip);
    } catch (error: unknown) {
      setCommentsError(error instanceof Error ? error.message : "Could not load more comments.");
    } finally {
      setCommentsLoadingMore(false);
    }
  }

  if (!prompt) return null;

  const updatedLabel = formatDate(prompt.updatedAt || prompt.createdAt);
  const authorLabel = getPromptAuthorLabel(prompt);
  const previewImageSrc = getPromptImageSrc(prompt, props.defaultPromptImageUrl);
  const ownerUpn = (prompt.createdByUpn || "").trim().toLowerCase();
  const currentUpn = (currentUser.upn || "").trim().toLowerCase();
  const canManage = !!ownerUpn && !!currentUpn && ownerUpn === currentUpn;
  const savedByUpns = Array.isArray(prompt.savedByUpns) ? prompt.savedByUpns : [];
  const isBookmarked =
    !!currentUpn &&
    savedByUpns.some((upn) => (upn || "").trim().toLowerCase() === currentUpn);

  return (
    <Dialog
      open={props.open}
      onOpenChange={(_, data) => props.onOpenChange(data.open)}
    >
      <DialogSurface className="prompt-details-dialog">
        <DialogBody>
          <DialogTitle>
            <span className="prompt-details-title">
              <span className="prompt-app-icon" aria-hidden="true">
                {getAppIcon(prompt.app, props.appIcons)}
              </span>
              <span className="prompt-details-title-text">{prompt.title}</span>
              {prompt.isOfficial && (
                <Badge appearance="filled" color="success">
                  Official
                </Badge>
              )}
            </span>
          </DialogTitle>
          <DialogContent className="prompt-details-content">
            <div className="prompt-details-grid">
              <div className="prompt-details-main">
                <div className="prompt-details-metadata">
                  <Text as="span" size={200} className="prompt-details-meta-pill">
                    App: {prompt.app}
                  </Text>
                  {!!(prompt.agentName || "").trim() && (
                    <Text as="span" size={200} className="prompt-details-meta-pill">
                      Agent: {prompt.agentName}
                    </Text>
                  )}
                  <Text as="span" size={200} className="prompt-details-meta-pill">
                    Team: {prompt.team}
                  </Text>
                  <Text as="span" size={200} className="prompt-details-meta-pill">
                    Author: {authorLabel}
                  </Text>
                  <Text as="span" size={200} className="prompt-details-meta-pill">
                    Updated: {updatedLabel}
                  </Text>
                </div>

                <section className="prompt-details-section">
                  <Text weight="semibold" size={300} className="prompt-details-section-title">
                    Prompt
                  </Text>
                  <Text block className="prompt-details-copy">
                    {prompt.text}
                  </Text>
                </section>

                {!!prompt.examples?.length && (
                  <section className="prompt-details-section">
                    <Text weight="semibold" size={300} className="prompt-details-section-title">
                      Examples
                    </Text>
                    <div className="prompt-examples">
                      {prompt.examples.map((example, index) => (
                        <Text key={`${prompt.id}-example-${index}`} block className="prompt-example-item">
                          {example}
                        </Text>
                      ))}
                    </div>
                  </section>
                )}
              </div>

              <aside className="prompt-details-side">
                <section className="prompt-side-panel">
                  <Text weight="semibold" size={300} className="prompt-details-section-title">
                    Preview
                  </Text>
                  <div className="prompt-preview-media">
                    <img
                      className="prompt-preview-image"
                      src={previewImageSrc}
                      alt={`${prompt.title} cover`}
                      loading="lazy"
                      onError={(event) => {
                        const fallbackUrl = (props.defaultPromptImageUrl || "").trim();
                        const current = event.currentTarget.currentSrc || event.currentTarget.src;
                        if (!event.currentTarget.dataset.fallbackApplied && fallbackUrl && !current.includes(fallbackUrl)) {
                          event.currentTarget.dataset.fallbackApplied = "true";
                          event.currentTarget.src = fallbackUrl;
                          return;
                        }
                        event.currentTarget.src = defaultPromptImage;
                      }}
                    />
                  </div>
                </section>

                <section className="prompt-side-panel">
                  <Text weight="semibold" size={300} className="prompt-details-section-title">
                    Actions
                  </Text>
                  <div className="prompt-inline-actions">
                    <Button
                      appearance="primary"
                      disabled={isInvalidSharePointPromptId}
                      onClick={() => props.onCopy(prompt)}
                    >
                      Copy
                    </Button>
                    <Button appearance="secondary" onClick={() => props.onShare(prompt)}>
                      Share
                    </Button>
                    <Button appearance="secondary" onClick={() => props.onToggleSave(prompt)}>
                      {isBookmarked ? "Bookmarked" : "Bookmark"}
                    </Button>
                    {!!(prompt.agentUrl || "").trim() && (
                      <Button
                        appearance="secondary"
                        onClick={() => window.open(prompt.agentUrl, "_blank", "noopener,noreferrer")}
                      >
                        Open agent
                      </Button>
                    )}
                    {props.isAdmin && (
                      <Button
                        appearance="secondary"
                        disabled={props.isOfficialToggleLoading || isInvalidSharePointPromptId}
                        onClick={() => props.onToggleOfficial(prompt, !prompt.isOfficial)}
                      >
                        {props.isOfficialToggleLoading
                          ? "Saving..."
                          : prompt.isOfficial
                            ? "Remove Official"
                            : "Mark Official"}
                      </Button>
                    )}
                    {canManage && (
                      <Button
                        appearance="secondary"
                        disabled={isInvalidSharePointPromptId}
                        onClick={() => props.onEdit(prompt)}
                      >
                        Edit
                      </Button>
                    )}
                    {canManage && (
                      <Button
                        appearance="secondary"
                        disabled={isInvalidSharePointPromptId}
                        onClick={() => props.onDelete(prompt)}
                      >
                        Delete
                      </Button>
                    )}
                    {isInvalidSharePointPromptId && (
                      <Text size={200} className="prompt-details-warning">
                        {sharePointPromptIdMessage}
                      </Text>
                    )}
                  </div>
                </section>

                <section className="prompt-side-panel">
                  <Text weight="semibold" size={300} className="prompt-details-section-title">
                    Attachments
                  </Text>
                  <div className="prompt-attachments-panel">
                    <input
                      ref={fileInputRef}
                      type="file"
                      accept="image/*,application/pdf"
                      className="prompt-attachments-input"
                      onChange={onAttachmentChange}
                    />
                    <Button
                      appearance="secondary"
                      onClick={() => fileInputRef.current?.click()}
                      disabled={isUploadingAttachment || isInvalidSharePointPromptId}
                    >
                      {isUploadingAttachment ? "Uploading..." : "Add attachment"}
                    </Button>
                    {attachmentsLoading ? (
                      <Text size={200}>Loading attachments...</Text>
                    ) : attachments.length === 0 ? (
                      <div className="prompt-attachments-empty">
                        <Text size={200}>No attachments yet.</Text>
                      </div>
                    ) : (
                      <ul className="prompt-attachments-list">
                        {attachments.map((attachment) => (
                          <li key={attachment.id} className="prompt-attachment-item">
                            <div className="prompt-attachment-main">
                              {isImageAttachment(attachment) && (
                                <a
                                  className="prompt-attachment-thumb-link"
                                  href={attachment.url}
                                  target="_blank"
                                  rel="noreferrer"
                                  aria-label={`Open image ${attachment.fileName}`}
                                >
                                  <img
                                    src={attachment.url}
                                    alt={attachment.fileName}
                                    className="prompt-attachment-thumb"
                                    loading="lazy"
                                  />
                                </a>
                              )}
                              <Text block size={200} weight="semibold">
                                {attachment.fileName}
                              </Text>
                              <Text block size={100}>
                                {formatBytes(attachment.size)} • {formatDate(attachment.uploadedAt || attachment.createdAt || "")}
                              </Text>
                            </div>
                            <a
                              className="prompt-attachment-link"
                              href={attachment.url}
                              target="_blank"
                              rel="noreferrer"
                            >
                              Download
                            </a>
                          </li>
                        ))}
                      </ul>
                    )}
                    {attachmentsError && (
                      <Text size={200} className="prompt-attachments-error">
                        {attachmentsError}
                      </Text>
                    )}
                  </div>
                </section>

                <section className="prompt-side-panel">
                  <Text weight="semibold" size={300} className="prompt-details-section-title">
                    Comments
                  </Text>
                  <div className="prompt-comments-panel">
                    <div className="prompt-comments-feed">
                      {commentsLoading ? (
                        <Text size={200}>Loading comments...</Text>
                      ) : comments.length === 0 ? (
                        <div className="prompt-comments-empty">
                          <Text size={200}>No comments yet.</Text>
                        </div>
                      ) : (
                        <ul className="prompt-comments-list">
                          {comments.map((comment) => (
                            <li key={comment.id} className="prompt-comment-item">
                              <Text block size={200} weight="semibold">
                                {getCommentAuthorLabel(comment)}
                              </Text>
                              <Text block size={100} className="prompt-comment-meta">
                                {formatDateTime(comment.createdAt)}
                              </Text>
                              <Text block size={200} className="prompt-comment-text">
                                {comment.text}
                              </Text>
                            </li>
                          ))}
                        </ul>
                      )}

                      {nextCommentsSkip !== null && (
                        <Button appearance="secondary" onClick={onLoadMoreComments} disabled={commentsLoadingMore}>
                          {commentsLoadingMore ? "Loading..." : "Load older comments"}
                        </Button>
                      )}
                    </div>

                    <div className="prompt-comment-editor">
                      <Textarea
                        value={commentText}
                        resize="vertical"
                        onChange={(_, data) => setCommentText(data.value)}
                        placeholder="Leave a comment"
                      />
                      <Button
                        appearance="primary"
                        onClick={onSubmitComment}
                        disabled={isSubmittingComment || !commentText.trim() || isInvalidSharePointPromptId}
                      >
                        {isSubmittingComment ? "Posting..." : "Leave Comment"}
                      </Button>
                    </div>

                    {commentsError && (
                      <Text size={200} className="prompt-comments-error">
                        {commentsError}
                      </Text>
                    )}
                  </div>
                </section>
              </aside>
            </div>
          </DialogContent>
          <DialogActions>
            <DialogTrigger disableButtonEnhancement>
              <Button appearance="secondary">Close</Button>
            </DialogTrigger>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}
