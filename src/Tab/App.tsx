import * as React from "react";
import HomePage from "./pages/HomePage";
import ProfilePage from "./pages/ProfilePage";
import AgentsPage from "./pages/AgentsPage";
import SubmitAgentPage from "./pages/SubmitAgentPage";
import PromptsPage from "./pages/PromptsPage";
import UseCasesPage from "./pages/UseCasesPage";
import AdminPage from "./pages/AdminPage";
import { useCurrentUser } from "./hooks/useCurrentUser";

import {
  Title1,
  Body1,
  Divider,
  makeStyles,
  TabList,
  Tab,
  tokens,
} from "@fluentui/react-components";
import {
  PersonRegular,
  AppsRegular,
  BookOpenRegular,
  ClipboardTaskRegular,
  HomeRegular,
  AgentsAddRegular,
  SettingsRegular,
} from "@fluentui/react-icons";


type PageKey = "home" | "profile" | "agents" | "submitagent" | "prompts" | "usecases" | "admin";
type ThemeMode = "light" | "dark";
type UseCasesStartDest = "hub" | "mine";

const useStyles = makeStyles({
  root: {
    display: "grid",
    gridTemplateColumns: "280px 1fr",
    height: "100vh",
  },
  nav: {
    padding: "20px",
    borderRight: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground2,
  },

  contentCanvas: {
    backgroundColor: tokens.colorNeutralBackground3,
    padding: "24px",
    overflow: "auto",
  },

  contentSurface: {
    maxWidth: "1100px",
    backgroundColor: tokens.colorNeutralBackground1,
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    borderRadius: "14px",
    boxShadow: tokens.shadow16,
    padding: "24px",
  },

  header: {
    display: "flex",
    flexDirection: "column",
    gap: "6px",
    marginBottom: "16px",
  },
  section: {
    marginTop: "16px",
  },
});

export default function App(props: { themeMode: ThemeMode; onToggleTheme: () => void }) {
  const styles = useStyles();
  const currentUser = useCurrentUser();
  const [page, setPage] = React.useState<PageKey>("home");
  const [useCasesNavEpoch, setUseCasesNavEpoch] = React.useState(0);
  const [useCasesStartDest, setUseCasesStartDest] = React.useState<UseCasesStartDest>("hub");
  const [isAdmin, setIsAdmin] = React.useState(false);

  React.useEffect(() => {
    let isActive = true;

    async function loadMe() {
      try {
        const response = await fetch("/api/me", {
          headers: {
            "x-user-upn": currentUser.upn,
            "x-user-name": currentUser.name,
          },
        });
        if (!response.ok) return;
        const payload = (await response.json().catch(() => null)) as { isAdmin?: unknown } | null;
        if (!isActive) return;
        setIsAdmin(payload?.isAdmin === true);
      } catch {
        if (isActive) {
          setIsAdmin(false);
        }
      }
    }

    void loadMe();
    return () => {
      isActive = false;
    };
  }, [currentUser.name, currentUser.upn]);

  React.useEffect(() => {
    if (!isAdmin && page === "admin") {
      setPage("home");
    }
  }, [isAdmin, page]);

  function navigateTo(nextPage: PageKey, options?: { useCasesDest?: UseCasesStartDest }) {
    setPage(nextPage);
    if (nextPage === "usecases") {
      setUseCasesStartDest(options?.useCasesDest ?? "hub");
      setUseCasesNavEpoch((value) => value + 1);
    }
  }

  return (
    <div className={styles.root}>
      <aside className={styles.nav}>
        <div className={styles.header}>
          <Title1>Adoption Arcade</Title1>
          <Body1>Agents • Prompts • Use cases</Body1>
        </div>

        <Divider />

        <div className={styles.section}>
          <TabList
            selectedValue={page}
            onTabSelect={(_, data) => {
              const nextPage = data.value as PageKey;
              navigateTo(nextPage, nextPage === "usecases" ? { useCasesDest: "hub" } : undefined);
            }}
            vertical
            appearance="transparent"
          >
            <Tab value="home" icon={<HomeRegular />}>
              Home
            </Tab>
            <Tab value="profile" icon={<PersonRegular />}>
              Profile
            </Tab>
            <Tab value="agents" icon={<AppsRegular />}>
              Agent Catalog
            </Tab>
            <Tab value="submitagent" icon={<AgentsAddRegular />}>
              Submit Agent
            </Tab>
            <Tab value="prompts" icon={<BookOpenRegular />}>
              Prompt Library
            </Tab>
            <Tab
              value="usecases"
              icon={<ClipboardTaskRegular />}
              onClick={() => {
                if (page === "usecases") {
                  setUseCasesStartDest("hub");
                  setUseCasesNavEpoch((value) => value + 1);
                }
              }}
            >
              Submit Use Case
            </Tab>
            {isAdmin && (
              <Tab value="admin" icon={<SettingsRegular />}>
                Admin
              </Tab>
            )}
          </TabList>
        </div>
      </aside>

      <main className={styles.contentCanvas}>
        <div className={styles.contentSurface}>
          {page === "home" && (
            <HomePage 
              themeMode={props.themeMode} 
              onToggleTheme={props.onToggleTheme}
              onNavigate={(nextPage) => navigateTo(nextPage as PageKey)}
            />
          )}
          {page === "profile" && (
            <ProfilePage
              onNavigate={(target) => {
                if (target === "prompts") {
                  navigateTo("prompts");
                  return;
                }
                if (target === "agents") {
                  navigateTo("agents");
                  return;
                }
                if (target === "usecasesMine") {
                  navigateTo("usecases", { useCasesDest: "mine" });
                  return;
                }
                navigateTo("usecases", { useCasesDest: "hub" });
              }}
            />
          )}
          {page === "agents" && <AgentsPage />}
          {page === "submitagent" && <SubmitAgentPage />}
          {page === "prompts" && <PromptsPage />}
          {page === "usecases" && (
            <UseCasesPage key={`usecases-${useCasesNavEpoch}`} initialDest={useCasesStartDest} />
          )}
          {page === "admin" && (
            <AdminPage
              isAdmin={isAdmin}
              currentUserUpn={currentUser.upn}
              currentUserName={currentUser.name}
            />
          )}
        </div>
      </main>



    </div>
  );
}
