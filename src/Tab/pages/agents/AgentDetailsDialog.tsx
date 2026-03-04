import * as React from "react";
import {
  Badge,
  Button,
  Dialog,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
  Text,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import { DismissRegular, DocumentRegular, ImageRegular } from "@fluentui/react-icons";
import { CurrentUser } from "../../hooks/useCurrentUser";
import { AgentAttachmentRecord, AgentRecord } from "../../models/agent";
import defaultAgentImage from "../../assets/default-agent.jpg";

const useStyles = makeStyles({
  surface: {
    width: "min(1160px, calc(100vw - 24px))",
    maxWidth: "1160px",
  },
  topGrid: {
    display: "grid",
    gap: "20px",
    gridTemplateColumns: "minmax(0, 58%) minmax(0, 42%)",
    alignItems: "start",
    "@media (max-width: 980px)": {
      gridTemplateColumns: "1fr",
    },
  },
  mediaColumn: {
    display: "grid",
    gap: "10px",
    minWidth: 0,
  },
  heroImage: {
    width: "100%",
    minHeight: "260px",
    maxHeight: "480px",
    objectFit: "cover",
    borderRadius: "10px",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground2,
  },
  thumbList: {
    display: "grid",
    gridTemplateColumns: "repeat(auto-fill, minmax(80px, 1fr))",
    gap: "8px",
  },
  thumbButton: {
    padding: 0,
    border: `2px solid ${tokens.colorTransparentStroke}`,
    borderRadius: "8px",
    overflow: "hidden",
    backgroundColor: "transparent",
    cursor: "pointer",
  },
  thumbButtonActive: {
    borderColor: tokens.colorBrandStroke1,
  },
  thumbImage: {
    width: "100%",
    height: "64px",
    objectFit: "cover",
    display: "block",
  },
  metaColumn: {
    display: "grid",
    gap: "14px",
    minWidth: 0,
  },
  heading: {
    display: "grid",
    gap: "4px",
  },
  tags: {
    display: "flex",
    gap: "8px",
    flexWrap: "wrap",
  },
  section: {
    display: "grid",
    gap: "8px",
  },
  requirementsList: {
    margin: 0,
    paddingLeft: "18px",
    display: "grid",
    gap: "6px",
  },
  actions: {
    display: "flex",
    gap: "8px",
    flexWrap: "wrap",
  },
  promptsSection: {
    marginTop: "18px",
    display: "grid",
    gap: "8px",
  },
  promptList: {
    display: "grid",
    gap: "8px",
    maxHeight: "240px",
    overflow: "auto",
    paddingRight: "2px",
  },
  promptItem: {
    display: "flex",
    gap: "10px",
    justifyContent: "space-between",
    alignItems: "flex-start",
    padding: "10px 12px",
    borderRadius: "8px",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground2,
  },
  promptText: {
    whiteSpace: "pre-wrap",
    overflowWrap: "anywhere",
  },
  attachmentsSection: {
    marginTop: "18px",
    display: "grid",
    gap: "10px",
  },
  hiddenInput: {
    display: "none",
  },
  attachmentsList: {
    listStyle: "none",
    margin: 0,
    padding: 0,
    display: "grid",
    gap: "8px",
  },
  attachmentItem: {
    display: "flex",
    justifyContent: "space-between",
    alignItems: "flex-start",
    gap: "10px",
    padding: "10px 12px",
    borderRadius: "8px",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground2,
  },
  attachmentMain: {
    display: "grid",
    gap: "2px",
    minWidth: 0,
  },
  emptyBox: {
    padding: "12px",
    borderRadius: "8px",
    border: `1px dashed ${tokens.colorNeutralStroke2}`,
    color: tokens.colorNeutralForeground3,
    backgroundColor: tokens.colorNeutralBackground2,
  },
});

function isImageAttachment(attachment: AgentAttachmentRecord): boolean {
  return (attachment.contentType || "").toLowerCase().startsWith("image/");
}

type AgentDetailsDialogProps = {
  open: boolean;
  agent: AgentRecord | null;
  defaultAgentImageUrl?: string;
  currentUser: CurrentUser;
  onClose: () => void;
  onOpenAgent: (agent: AgentRecord) => void;
  onCopyLink: (agent: AgentRecord) => void;
  onCopyPrompt: (prompt: string) => void;
  onAddAttachments: (agent: AgentRecord, files: File[]) => void | Promise<void>;
  canManage: boolean;
  isAdmin: boolean;
  isMarkOfficialLoading: boolean;
  onMarkOfficial: (agent: AgentRecord) => void;
  onEdit: (agent: AgentRecord) => void;
  onDelete: (agent: AgentRecord) => void;
};

export default function AgentDetailsDialog({
  open,
  agent,
  defaultAgentImageUrl,
  currentUser,
  onClose,
  onOpenAgent,
  onCopyLink,
  onCopyPrompt,
  onAddAttachments,
  canManage,
  isAdmin,
  isMarkOfficialLoading,
  onMarkOfficial,
  onEdit,
  onDelete,
}: AgentDetailsDialogProps) {
  const styles = useStyles();
  const fileInputRef = React.useRef<HTMLInputElement>(null);
  const [thumbIndex, setThumbIndex] = React.useState(0);

  React.useEffect(() => {
    setThumbIndex(0);
  }, [agent?.id]);

  if (!agent) {
    return null;
  }

  const screenshots = agent.screenshots.length > 0 ? agent.screenshots : [];
  const fallbackHeroImage = agent.iconUrl || defaultAgentImageUrl || defaultAgentImage;
  const heroImage = screenshots[thumbIndex] || screenshots[0] || fallbackHeroImage;
  const galleryImages = screenshots.length > 0 ? screenshots : [fallbackHeroImage];
  const attachments = agent.attachments || [];
  const displayTags = agent.tags;
  const descriptionText =
    (agent.longDescription || "").trim() || (agent.short || "").trim() || "No description available.";
  const canOpen = !!agent.agentUrl.trim();
  const ownerUpn = (agent.createdByUpn || "").trim().toLowerCase();
  const isCreator =
    !!currentUser.upn.trim() &&
    !!ownerUpn &&
    currentUser.upn.trim().toLowerCase() === ownerUpn;

  return (
    <Dialog
      open={open}
      modalType="modal"
      onOpenChange={(_, data) => {
        if (!data.open) {
          onClose();
        }
      }}
    >
      <DialogSurface className={styles.surface}>
        <DialogBody>
          <DialogTitle
            action={
              <Button appearance="subtle" icon={<DismissRegular />} aria-label="Close" onClick={onClose} />
            }
          >
            Agent details
          </DialogTitle>

          <DialogContent>
            <div className={styles.topGrid}>
              <div className={styles.mediaColumn}>
                <img
                  className={styles.heroImage}
                  src={heroImage}
                  alt={`${agent.name} preview`}
                  onError={(event) => {
                    event.currentTarget.src = defaultAgentImage;
                  }}
                />
                <div className={styles.thumbList}>
                  {galleryImages.map((screenshot, index) => (
                    <button
                      type="button"
                      key={`${screenshot}-${index}`}
                      className={`${styles.thumbButton} ${index === thumbIndex ? styles.thumbButtonActive : ""}`}
                      onClick={() => setThumbIndex(index)}
                      aria-label={`Show image ${index + 1}`}
                    >
                      <img
                        className={styles.thumbImage}
                        src={screenshot}
                        alt={`${agent.name} screenshot ${index + 1}`}
                        onError={(event) => {
                          event.currentTarget.src = defaultAgentImage;
                        }}
                      />
                    </button>
                  ))}
                </div>
              </div>

              <div className={styles.metaColumn}>
                <div className={styles.heading}>
                  <div style={{ display: "flex", alignItems: "center", gap: "8px", flexWrap: "wrap" }}>
                    <Text weight="semibold" size={600}>
                      {agent.name}
                    </Text>
                    {agent.isOfficial && (
                      <Badge appearance="filled" color="success">
                        Official
                      </Badge>
                    )}
                  </div>
                  <Text size={300}>By {agent.author}</Text>
                </div>

                <div className={styles.tags}>
                  {displayTags.map((tag) => (
                    <span key={tag} className="agent-tag">
                      {tag}
                    </span>
                  ))}
                </div>

                <div className={styles.section}>
                  <Text weight="semibold">Description</Text>
                  <Text>{descriptionText}</Text>
                </div>

                <div className={styles.section}>
                  <Text weight="semibold">Requirements</Text>
                  {agent.requirements.length > 0 ? (
                    <ul className={styles.requirementsList}>
                      {agent.requirements.map((requirement) => (
                        <li key={requirement}>
                          <Text size={200}>{requirement}</Text>
                        </li>
                      ))}
                    </ul>
                  ) : (
                    <div className={styles.emptyBox}>
                      <Text size={200}>No requirements listed.</Text>
                    </div>
                  )}
                </div>

                <div className={styles.actions}>
                  <Button appearance="primary" disabled={!canOpen} onClick={() => onOpenAgent(agent)}>
                    Open agent
                  </Button>
                  <Button appearance="secondary" onClick={() => onCopyLink(agent)}>
                    Copy link
                  </Button>
                  {isAdmin && !agent.isOfficial && (
                    <Button
                      appearance="secondary"
                      disabled={isMarkOfficialLoading}
                      onClick={() => onMarkOfficial(agent)}
                    >
                      {isMarkOfficialLoading ? "Saving..." : "Mark Official"}
                    </Button>
                  )}
                  {canManage && (
                    <Button appearance="secondary" onClick={() => onEdit(agent)}>
                      Edit
                    </Button>
                  )}
                  {canManage && (
                    <Button appearance="secondary" onClick={() => onDelete(agent)}>
                      Delete
                    </Button>
                  )}
                </div>
                {!canOpen && <Text size={200}>No link provided yet.</Text>}
              </div>
            </div>

            <div className={styles.promptsSection}>
              <Text weight="semibold">Sample prompts</Text>
              {agent.prompts.length > 0 ? (
                <div className={styles.promptList}>
                  {agent.prompts.map((prompt, index) => (
                    <div key={`${prompt}-${index}`} className={styles.promptItem}>
                      <Text className={styles.promptText} size={200}>
                        {prompt}
                      </Text>
                      <Button appearance="subtle" size="small" onClick={() => onCopyPrompt(prompt)}>
                        Copy
                      </Button>
                    </div>
                  ))}
                </div>
              ) : (
                <div className={styles.emptyBox}>
                  <Text size={200}>No sample prompts yet.</Text>
                </div>
              )}
            </div>

            <div className={styles.attachmentsSection}>
              <Text weight="semibold">Attachments</Text>

              {isCreator && (
                <>
                  <input
                    ref={fileInputRef}
                    className={styles.hiddenInput}
                    type="file"
                    accept=".png,.jpg,.jpeg,.webp,.gif,.pdf"
                    multiple
                    onChange={(event) => {
                      const files = Array.from(event.target.files || []);
                      event.target.value = "";
                      if (files.length > 0) {
                        void onAddAttachments(agent, files);
                      }
                    }}
                  />
                  <Button appearance="secondary" onClick={() => fileInputRef.current?.click()}>
                    Add attachment
                  </Button>
                </>
              )}

              {attachments.length > 0 ? (
                <ul className={styles.attachmentsList}>
                  {attachments.map((attachment) => (
                    <li key={attachment.id} className={styles.attachmentItem}>
                      <div className={styles.attachmentMain}>
                        <Text size={200}>
                          {isImageAttachment(attachment) ? (
                            <ImageRegular fontSize={16} style={{ marginRight: 6, verticalAlign: "text-bottom" }} />
                          ) : (
                            <DocumentRegular fontSize={16} style={{ marginRight: 6, verticalAlign: "text-bottom" }} />
                          )}
                          {attachment.name}
                        </Text>
                        <Text size={100}>
                          {(attachment.uploadedByName || attachment.uploadedByUpn) &&
                            `Uploaded by ${attachment.uploadedByName || attachment.uploadedByUpn}`}
                        </Text>
                      </div>
                      <a href={attachment.url} target="_blank" rel="noreferrer" className="prompt-attachment-link">
                        Open
                      </a>
                    </li>
                  ))}
                </ul>
              ) : (
                <div className={styles.emptyBox}>
                  <Text size={200}>No attachments yet.</Text>
                </div>
              )}
            </div>
          </DialogContent>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}
