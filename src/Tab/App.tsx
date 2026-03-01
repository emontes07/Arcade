import * as React from "react";
import HomePage from "./pages/HomePage";
import ProfilePage from "./pages/ProfilePage";
import AgentsPage from "./pages/AgentsPage";
import SubmitAgentPage from "./pages/SubmitAgentPage";
import PromptsPage from "./pages/PromptsPage";
import UseCasesPage from "./pages/UseCasesPage";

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
} from "@fluentui/react-icons";


type PageKey = "home" | "profile" | "agents" | "submitagent" | "prompts" | "usecases";
type ThemeMode = "light" | "dark";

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
  const [page, setPage] = React.useState<PageKey>("home");
  const [useCasesNavEpoch, setUseCasesNavEpoch] = React.useState(0);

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
              setPage(nextPage);
              if (nextPage === "usecases") {
                setUseCasesNavEpoch((value) => value + 1);
              }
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
                  setUseCasesNavEpoch((value) => value + 1);
                }
              }}
            >
              Submit Use Case
            </Tab>
          </TabList>
        </div>
      </aside>

      <main className={styles.contentCanvas}>
        <div className={styles.contentSurface}>
          {page === "home" && (
            <HomePage themeMode={props.themeMode} onToggleTheme={props.onToggleTheme} />
          )}
          {page === "profile" && <ProfilePage />}
          {page === "agents" && <AgentsPage />}
          {page === "submitagent" && <SubmitAgentPage />}
          {page === "prompts" && <PromptsPage />}
          {page === "usecases" && <UseCasesPage key={`usecases-${useCasesNavEpoch}`} />}
        </div>
      </main>



    </div>
  );
}
