import * as React from "react";
import {
  Body1,
  Button,
  Card,
  Link,
  Subtitle1,
  Text,
  Title1,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import {
  BookOpenRegular,
  ClipboardTaskRegular,
  DataTrendingRegular,
  DocumentTextRegular,
  LightbulbRegular,
  QuestionCircleRegular,
  RocketRegular,
  ShieldRegular,
} from "@fluentui/react-icons";

type PageKey = "home" | "profile" | "agents" | "submitagent" | "prompts" | "usecases";

interface HomePageProps {
  themeMode: "light" | "dark";
  onToggleTheme: () => void;
  onNavigate?: (page: PageKey) => void;
}

const useStyles = makeStyles({
  root: {
    display: "grid",
    gap: "18px",
  },
  header: {
    display: "flex",
    justifyContent: "space-between",
    alignItems: "flex-start",
    flexWrap: "wrap",
    gap: "14px",
  },
  headerText: {
    display: "grid",
    gap: "6px",
    minWidth: 0,
  },
  section: {
    display: "grid",
    gap: "10px",
  },
  sectionSubtext: {
    color: tokens.colorNeutralForeground2,
  },
  gridThree: {
    display: "grid",
    gridTemplateColumns: "repeat(3, minmax(0, 1fr))",
    gap: "12px",
    "@media (max-width: 980px)": {
      gridTemplateColumns: "1fr",
    },
  },
  card: {
    display: "grid",
    gap: "10px",
    padding: "14px",
    borderRadius: "12px",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    boxShadow: "0 6px 18px rgba(12, 18, 26, 0.08)",
    backgroundColor: tokens.colorNeutralBackground1,
  },
  cardTitle: {
    display: "inline-flex",
    alignItems: "center",
    gap: "8px",
    fontWeight: 600,
  },
  bulletList: {
    margin: 0,
    paddingLeft: "18px",
    display: "grid",
    gap: "6px",
  },
  quickActions: {
    display: "grid",
    gridTemplateColumns: "repeat(3, minmax(0, 1fr))",
    gap: "12px",
    "@media (max-width: 980px)": {
      gridTemplateColumns: "1fr",
    },
  },
  actionCard: {
    display: "grid",
    gap: "10px",
    padding: "14px",
    borderRadius: "12px",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    boxShadow: "0 6px 18px rgba(12, 18, 26, 0.08)",
  },
  linksGrid: {
    display: "grid",
    gridTemplateColumns: "repeat(2, minmax(0, 1fr))",
    gap: "10px 12px",
    "@media (max-width: 680px)": {
      gridTemplateColumns: "1fr",
    },
  },
  resourceLink: {
    display: "inline-flex",
    alignItems: "center",
    gap: "8px",
  },
  activityGrid: {
    display: "grid",
    gridTemplateColumns: "repeat(4, minmax(0, 1fr))",
    gap: "12px",
    "@media (max-width: 980px)": {
      gridTemplateColumns: "repeat(2, minmax(0, 1fr))",
    },
    "@media (max-width: 540px)": {
      gridTemplateColumns: "1fr",
    },
  },
  activityCard: {
    display: "grid",
    gap: "6px",
    padding: "14px",
    borderRadius: "12px",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    boxShadow: "0 6px 18px rgba(12, 18, 26, 0.08)",
    backgroundColor: tokens.colorNeutralBackground1,
  },
  activityLabel: {
    color: tokens.colorNeutralForeground2,
  },
  activityValue: {
    fontSize: "28px",
    lineHeight: "32px",
    fontWeight: 700,
  },
});

function clickTabByLabel(label: string): boolean {
  const tabs = Array.from(document.querySelectorAll<HTMLElement>('[role="tab"]'));
  const match = tabs.find((tab) => (tab.textContent || "").trim().toLowerCase() === label.toLowerCase());
  if (!match) return false;
  match.click();
  return true;
}

function clickButtonByText(label: string): boolean {
  const buttons = Array.from(document.querySelectorAll<HTMLButtonElement>("button"));
  const match = buttons.find((button) => (button.textContent || "").trim().toLowerCase() === label.toLowerCase());
  if (!match) return false;
  match.click();
  return true;
}

export default function HomePage(props: HomePageProps) {
  const styles = useStyles();

  function navigateTo(page: PageKey) {
    if (props.onNavigate) {
      props.onNavigate(page);
      return;
    }

    if (page === "prompts") {
      clickTabByLabel("Prompt Library");
      return;
    }
    if (page === "submitagent") {
      clickTabByLabel("Submit Agent");
      return;
    }
    if (page === "usecases") {
      clickTabByLabel("Submit Use Case");
    }
  }

  function openPromptSubmit() {
    navigateTo("prompts");
    window.setTimeout(() => {
      clickButtonByText("Submit Prompt");
    }, 240);
  }

  return (
    <div className={styles.root}>
      <div className={styles.header}>
        <div className={styles.headerText}>
          <Title1 style={{ margin: 0 }}>Adoption Arcade</Title1>
          <Body1 style={{ margin: 0 }}>
            Discover what is new, jump into key actions, and keep your adoption momentum moving.
          </Body1>
        </div>
        <Button appearance="secondary" onClick={props.onToggleTheme}>
          Switch to {props.themeMode === "light" ? "Dark" : "Light"} Mode
        </Button>
      </div>

      <section className={styles.section}>
        <Subtitle1 style={{ margin: 0 }}>What&apos;s new</Subtitle1>
        <Body1 className={styles.sectionSubtext}>Latest highlights across the ecosystem.</Body1>
        <div className={styles.gridThree}>
          <Card className={styles.card}>
            <Text className={styles.cardTitle}>
              <RocketRegular fontSize={18} />
              New agents
            </Text>
            <ul className={styles.bulletList}>
              <li><Body1>Policy Navigator Assistant</Body1></li>
              <li><Body1>Executive Brief Generator</Body1></li>
              <li><Body1>Field Ops Checklist Builder</Body1></li>
            </ul>
          </Card>

          <Card className={styles.card}>
            <Text className={styles.cardTitle}>
              <LightbulbRegular fontSize={18} />
              New prompts
            </Text>
            <ul className={styles.bulletList}>
              <li><Body1>Monthly business review summary</Body1></li>
              <li><Body1>Stakeholder update email draft</Body1></li>
              <li><Body1>Customer handoff note template</Body1></li>
            </ul>
          </Card>

          <Card className={styles.card}>
            <Text className={styles.cardTitle}>
              <DataTrendingRegular fontSize={18} />
              Trending use cases
            </Text>
            <ul className={styles.bulletList}>
              <li><Body1>Meeting follow-up automation</Body1></li>
              <li><Body1>Sales opportunity qualification</Body1></li>
              <li><Body1>Onboarding knowledge assistant</Body1></li>
            </ul>
          </Card>
        </div>
      </section>

      <section className={styles.section}>
        <Subtitle1 style={{ margin: 0 }}>Quick actions</Subtitle1>
        <Body1 className={styles.sectionSubtext}>Start contributing in a single click.</Body1>
        <div className={styles.quickActions}>
          <Card className={styles.actionCard}>
            <Text className={styles.cardTitle}>
              <BookOpenRegular fontSize={18} />
              Submit a Prompt
            </Text>
            <Body1>Open Prompt Library and start a new prompt submission.</Body1>
            <Button appearance="primary" onClick={openPromptSubmit}>Open</Button>
          </Card>

          <Card className={styles.actionCard}>
            <Text className={styles.cardTitle}>
              <RocketRegular fontSize={18} />
              Submit an Agent
            </Text>
            <Body1>Add your agent to the shared community catalog.</Body1>
            <Button appearance="primary" onClick={() => navigateTo("submitagent")}>Open</Button>
          </Card>

          <Card className={styles.actionCard}>
            <Text className={styles.cardTitle}>
              <ClipboardTaskRegular fontSize={18} />
              Submit a Use Case
            </Text>
            <Body1>Capture and share impact stories from your team.</Body1>
            <Button appearance="primary" onClick={() => navigateTo("usecases")}>Open</Button>
          </Card>
        </div>
      </section>

      <section className={styles.section}>
        <Subtitle1 style={{ margin: 0 }}>Learning &amp; Resources</Subtitle1>
        <Body1 className={styles.sectionSubtext}>Helpful references for Copilot adoption.</Body1>
        <Card className={styles.card}>
          <div className={styles.linksGrid}>
            <Link
              className={styles.resourceLink}
              href="https://contoso.sharepoint.com/sites/copilot-playbook"
              target="_blank"
              rel="noreferrer"
            >
              <BookOpenRegular fontSize={18} />
              Copilot Playbook
            </Link>
            <Link
              className={styles.resourceLink}
              href="https://contoso.sharepoint.com/sites/copilot-office-hours"
              target="_blank"
              rel="noreferrer"
            >
              <DocumentTextRegular fontSize={18} />
              Office Hours
            </Link>
            <Link
              className={styles.resourceLink}
              href="https://contoso.sharepoint.com/sites/copilot-governance"
              target="_blank"
              rel="noreferrer"
            >
              <ShieldRegular fontSize={18} />
              Governance
            </Link>
            <Link
              className={styles.resourceLink}
              href="https://contoso.sharepoint.com/sites/copilot-faq"
              target="_blank"
              rel="noreferrer"
            >
              <QuestionCircleRegular fontSize={18} />
              FAQ
            </Link>
          </div>
        </Card>
      </section>

      <section className={styles.section}>
        <Subtitle1 style={{ margin: 0 }}>Your activity</Subtitle1>
        <Body1 className={styles.sectionSubtext}>Static preview of personal contribution metrics.</Body1>
        <div className={styles.activityGrid}>
          <Card className={styles.activityCard}>
            <Text className={styles.activityLabel}>Bookmarked prompts</Text>
            <Text className={styles.activityValue}>3</Text>
          </Card>
          <Card className={styles.activityCard}>
            <Text className={styles.activityLabel}>My prompts</Text>
            <Text className={styles.activityValue}>5</Text>
          </Card>
          <Card className={styles.activityCard}>
            <Text className={styles.activityLabel}>My agents</Text>
            <Text className={styles.activityValue}>2</Text>
          </Card>
          <Card className={styles.activityCard}>
            <Text className={styles.activityLabel}>My use cases</Text>
            <Text className={styles.activityValue}>1</Text>
          </Card>
        </div>
      </section>
    </div>
  );
}
