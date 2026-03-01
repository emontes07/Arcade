import * as React from "react";
import { 
  Title1, 
  Title2,
  Body1, 
  Button, 
  Link,
  makeStyles, 
  tokens 
} from "@fluentui/react-components";
import {
  CheckmarkCircleRegular,
  DataTrendingRegular,
  BookRegular,
  RocketRegular,
  BookOpenRegular,
  AppsFilled,
  ClipboardTaskRegular,
} from "@fluentui/react-icons";

type PageKey = "home" | "profile" | "agents" | "submitagent" | "prompts" | "usecases";

const useStyles = makeStyles({
  root: {
    display: "grid",
    gap: "24px",
  },
  header: {
    display: "grid",
    gap: "8px",
    marginBottom: "8px",
  },
  section: {
    display: "grid",
    gap: "16px",
  },
  sectionTitle: {
    display: "flex",
    alignItems: "center",
    gap: "8px",
  },
  whatsNewGrid: {
    display: "grid",
    gridTemplateColumns: "repeat(auto-fit, minmax(280px, 1fr))",
    gap: "16px",
  },
  card: {
    display: "grid",
    gap: "12px",
    padding: "16px",
    borderRadius: "12px",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground1,
  },
  cardTitle: {
    display: "flex",
    alignItems: "center",
    gap: "8px",
    fontWeight: 600,
  },
  bulletList: {
    display: "grid",
    gap: "8px",
    paddingLeft: "0px",
    listStyle: "none",
  },
  bulletItem: {
    display: "flex",
    gap: "8px",
    alignItems: "flex-start",
  },
  quickActionsGrid: {
    display: "grid",
    gridTemplateColumns: "repeat(auto-fit, minmax(200px, 1fr))",
    gap: "16px",
  },
  actionButton: {
    height: "120px",
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
    justifyContent: "center",
    gap: "8px",
    textAlign: "center",
    padding: "16px",
    backgroundColor: tokens.colorNeutralBackground1,
    borderRadius: "12px",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    cursor: "pointer",
    transition: "all 0.2s ease",
    ":hover": {
      borderColor: tokens.colorBrandStroke1,
      backgroundColor: tokens.colorNeutralBackground2,
    },
  },
  learningGrid: {
    display: "grid",
    gridTemplateColumns: "repeat(auto-fit, minmax(200px, 1fr))",
    gap: "12px",
  },
  learningCard: {
    display: "grid",
    gap: "8px",
    padding: "12px",
    borderRadius: "12px",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground1,
  },
  learningLink: {
    display: "flex",
    alignItems: "center",
    gap: "8px",
  },
  activityGrid: {
    display: "grid",
    gridTemplateColumns: "repeat(auto-fit, minmax(180px, 1fr))",
    gap: "12px",
  },
  activityTile: {
    display: "grid",
    gap: "8px",
    padding: "16px",
    borderRadius: "12px",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground1,
  },
  activityCount: {
    fontSize: "32px",
    fontWeight: 700,
    lineHeight: "36px",
    color: tokens.colorBrandForeground1,
  },
  activityLabel: {
    fontSize: "13px",
    color: tokens.colorNeutralForeground3,
  },
});

interface HomePageProps {
  themeMode: "light" | "dark";
  onToggleTheme: () => void;
  onNavigate?: (page: PageKey) => void;
}

export default function HomePage(props: HomePageProps) {
  const styles = useStyles();

  const handleNavigate = (page: PageKey) => {
    if (props.onNavigate) {
      props.onNavigate(page);
    }
  };

  return (
    <div className={styles.root}>
      {/* Header */}
      <div className={styles.header}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", gap: "12px" }}>
          <div>
            <Title1 style={{ display: "block", marginBottom: "4px" }}>Welcome to Adoption Arcade</Title1>
            <Body1 style={{ display: "block", color: tokens.colorNeutralForeground3 }}>
              Explore agents, prompts, and use cases to accelerate your Microsoft 365 adoption journey.
            </Body1>
          </div>
          <Button appearance="secondary" onClick={props.onToggleTheme} size="small">
            {props.themeMode === "light" ? "Dark" : "Light"} Mode
          </Button>
        </div>
      </div>

      {/* Section 1: What's New */}
      <section className={styles.section}>
        <div className={styles.sectionTitle}>
          <CheckmarkCircleRegular />
          <Title2>What's new</Title2>
        </div>
        <div className={styles.whatsNewGrid}>
          {/* New Agents Card */}
          <div className={styles.card}>
            <div className={styles.cardTitle}>
              <AppsFilled style={{ fontSize: "16px" }} />
              <span>New Agents</span>
            </div>
            <ul className={styles.bulletList}>
              <li className={styles.bulletItem}>
                <span style={{ color: tokens.colorBrandForeground1, fontWeight: 600 }}>•</span>
                <span>Sales Insights Agent — Real-time CRM data analysis</span>
              </li>
              <li className={styles.bulletItem}>
                <span style={{ color: tokens.colorBrandForeground1, fontWeight: 600 }}>•</span>
                <span>Meeting Assistant — Transcript summarization & actions</span>
              </li>
              <li className={styles.bulletItem}>
                <span style={{ color: tokens.colorBrandForeground1, fontWeight: 600 }}>•</span>
                <span>Document Classifier — Auto-categorize inbound files</span>
              </li>
            </ul>
          </div>

          {/* New Prompts Card */}
          <div className={styles.card}>
            <div className={styles.cardTitle}>
              <BookOpenRegular style={{ fontSize: "16px" }} />
              <span>New Prompts</span>
            </div>
            <ul className={styles.bulletList}>
              <li className={styles.bulletItem}>
                <span style={{ color: tokens.colorBrandForeground1, fontWeight: 600 }}>•</span>
                <span>Executive Summary Template — Quarterly reporting automation</span>
              </li>
              <li className={styles.bulletItem}>
                <span style={{ color: tokens.colorBrandForeground1, fontWeight: 600 }}>•</span>
                <span>Email Draft Assistant — Smart compose suggestions</span>
              </li>
              <li className={styles.bulletItem}>
                <span style={{ color: tokens.colorBrandForeground1, fontWeight: 600 }}>•</span>
                <span>Code Review Helper — GitHub integration prompt pack</span>
              </li>
            </ul>
          </div>

          {/* Trending Use Cases Card */}
          <div className={styles.card}>
            <div className={styles.cardTitle}>
              <DataTrendingRegular style={{ fontSize: "16px" }} />
              <span>Trending Use Cases</span>
            </div>
            <ul className={styles.bulletList}>
              <li className={styles.bulletItem}>
                <span style={{ color: tokens.colorBrandForeground1, fontWeight: 600 }}>•</span>
                <span>Customer Service Excellence — 142 teams powered</span>
              </li>
              <li className={styles.bulletItem}>
                <span style={{ color: tokens.colorBrandForeground1, fontWeight: 600 }}>•</span>
                <span>Sales Acceleration Program — 89% time savings reported</span>
              </li>
              <li className={styles.bulletItem}>
                <span style={{ color: tokens.colorBrandForeground1, fontWeight: 600 }}>•</span>
                <span>HR Onboarding Automation — 3-day setup, live in 2 weeks</span>
              </li>
            </ul>
          </div>
        </div>
      </section>

      {/* Section 2: Quick Actions */}
      <section className={styles.section}>
        <div className={styles.sectionTitle}>
          <RocketRegular />
          <Title2>Quick actions</Title2>
        </div>
        <div className={styles.quickActionsGrid}>
          <button
            className={styles.actionButton}
            onClick={() => handleNavigate("prompts")}
            style={{ border: "none" }}
          >
            <BookRegular style={{ fontSize: "24px", color: tokens.colorBrandForeground1 }} />
            <span style={{ fontWeight: 500, fontSize: "14px" }}>Submit a Prompt</span>
            <span style={{ fontSize: "12px", color: tokens.colorNeutralForeground3 }}>Share your templates</span>
          </button>

          <button
            className={styles.actionButton}
            onClick={() => handleNavigate("submitagent")}
            style={{ border: "none" }}
          >
            <AppsFilled style={{ fontSize: "24px", color: tokens.colorBrandForeground1 }} />
            <span style={{ fontWeight: 500, fontSize: "14px" }}>Submit an Agent</span>
            <span style={{ fontSize: "12px", color: tokens.colorNeutralForeground3 }}>Build & deploy AI</span>
          </button>

          <button
            className={styles.actionButton}
            onClick={() => handleNavigate("usecases")}
            style={{ border: "none" }}
          >
            <ClipboardTaskRegular style={{ fontSize: "24px", color: tokens.colorBrandForeground1 }} />
            <span style={{ fontWeight: 500, fontSize: "14px" }}>Submit a Use Case</span>
            <span style={{ fontSize: "12px", color: tokens.colorNeutralForeground3 }}>Document success stories</span>
          </button>
        </div>
      </section>

      {/* Section 3: Learning & Resources */}
      <section className={styles.section}>
        <div className={styles.sectionTitle}>
          <BookRegular />
          <Title2>Learning & Resources</Title2>
        </div>
        <div className={styles.learningGrid}>
          <div className={styles.learningCard}>
            <div style={{ fontWeight: 500, fontSize: "14px" }}>Copilot Playbook</div>
            <Link
              href="https://contoso.sharepoint.com/sites/adoption/playbook"
              target="_blank"
              className={styles.learningLink}
            >
              <span>Access playbook →</span>
            </Link>
          </div>

          <div className={styles.learningCard}>
            <div style={{ fontWeight: 500, fontSize: "14px" }}>Office Hours</div>
            <Link
              href="https://contoso.sharepoint.com/sites/adoption/events"
              target="_blank"
              className={styles.learningLink}
            >
              <span>Join session →</span>
            </Link>
          </div>

          <div className={styles.learningCard}>
            <div style={{ fontWeight: 500, fontSize: "14px" }}>Governance</div>
            <Link
              href="https://contoso.sharepoint.com/sites/adoption/governance"
              target="_blank"
              className={styles.learningLink}
            >
              <span>Review guidelines →</span>
            </Link>
          </div>

          <div className={styles.learningCard}>
            <div style={{ fontWeight: 500, fontSize: "14px" }}>FAQ</div>
            <Link
              href="https://contoso.sharepoint.com/sites/adoption/faq"
              target="_blank"
              className={styles.learningLink}
            >
              <span>Browse answers →</span>
            </Link>
          </div>
        </div>
      </section>

      {/* Section 4: Your Activity */}
      <section className={styles.section}>
        <div className={styles.sectionTitle}>
          <CheckmarkCircleRegular />
          <Title2>Your activity</Title2>
        </div>
        <div className={styles.activityGrid}>
          <div className={styles.activityTile}>
            <div className={styles.activityCount}>3</div>
            <div className={styles.activityLabel}>Bookmarked Prompts</div>
          </div>

          <div className={styles.activityTile}>
            <div className={styles.activityCount}>5</div>
            <div className={styles.activityLabel}>My Prompts</div>
          </div>

          <div className={styles.activityTile}>
            <div className={styles.activityCount}>2</div>
            <div className={styles.activityLabel}>My Agents</div>
          </div>

          <div className={styles.activityTile}>
            <div className={styles.activityCount}>1</div>
            <div className={styles.activityLabel}>My Use Cases</div>
          </div>
        </div>
      </section>
    </div>
  );
}
